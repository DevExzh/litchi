use super::{NAMESPACES, package};
use crate::{File, Key, OpenOptions, SourceMode, props};
use std::collections::BTreeMap;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const DRAWING: &str = r#"<w:r><w:drawing><wp:anchor relativeHeight="5" behindDoc="1"><wp:positionH relativeFrom="page"><wp:posOffset>-63500</wp:posOffset></wp:positionH><wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="3" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#;
const PICTURE: &str = r#"<w:r><w:drawing><wp:anchor relativeHeight="7" behindDoc="0"><wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>12700</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapTopAndBottom/><wp:docPr id="4" name="Image"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="image"/><a:srcRect l="12500" t="6000" r="18000" b="9000"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#;
const OLE: &str = r#"<w:r><w:object><o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" DrawAspect="Icon" r:id="embedded"/></w:object></w:r>"#;
const REV: &str = r#"<w:ins w:id="8" w:author="Ada" w:date="2020-04-12T09:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id="9" w:author="Bob"><w:r><w:delText>old</w:delText></w:r></w:del>"#;

fn open(body: &str, eager: bool) -> File {
    let xml = format!(
        r#"<w:document xmlns:w="{W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>{body}</w:body></w:document>"#
    );
    crate::open_bytes_with(
        package(&xml, None),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}
pub(super) fn document(eager: bool) -> File {
    open(
        &format!("<w:p>{DRAWING}{OLE}{PICTURE}{REV}</w:p><w:sectPr/>"),
        eager,
    )
}

fn values(file: &File, path: &str) -> BTreeMap<String, String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .map(|e| (e.key().to_owned(), e.value().to_string()))
        .collect()
}

fn put(file: &File, path: &str, key: &'static str, value: &str) -> File {
    file.set(path, props! { Key::wire(key) => value })
        .unwrap_or_else(|e| panic!("{path} {key}: {e}: {:?}", std::error::Error::source(&e)))
}

fn doc_xml(file: &File) -> String {
    use std::io::Read as _;
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut xml = String::new();
    zip.by_name("word/document.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn reopened(file: &File) -> File {
    crate::open_bytes(file.to_bytes().unwrap()).unwrap()
}

#[test]
fn section_geometry_is_scoped_and_survives_publication() {
    let body = r#"<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p><w:p/><w:sectPr><w:pgSz w:w="11900" w:h="16840"/></w:sectPr>"#;
    for eager in [false, true] {
        let original = open(body, eager);
        assert_eq!(
            super::query_paths(super::docx(&original), "section"),
            ["/section[1]", "/body/section[1]"]
        );
        let final_geometry = values(&original, "/body/section[1]");
        let mut file = original.clone();
        for (key, v) in [
            ("type", "oddPage"),
            ("pageWidth", "8in"),
            ("pageHeight", "10in"),
            ("orientation", "landscape"),
            ("marginTop", "-12pt"),
            ("marginBottom", "20pt"),
            ("marginLeft", "1in"),
            ("marginRight", "2in"),
            ("marginHeader", "0.25in"),
            ("marginFooter", "0.5in"),
            ("marginGutter", "0.125in"),
            ("columns", "2"),
            ("columnSpace", "12pt"),
            ("columns.separator", "true"),
        ] {
            file = put(&file, "/section[1]", key, v);
            let after = values(&file, "/section[1]");
            assert!(after.contains_key(key), "{key}");
            assert_eq!(values(&reopened(&file), "/section[1]"), after);
        }
        assert_eq!(values(&file, "/section[2]"), final_geometry);
        let file = put(&file, "/body/section[1]", "orientation", "landscape");
        assert_eq!(values(&file, "/section[2]")["orientation"], "landscape");
    }
}

#[test]
fn section_edits_address_the_source_when_markup_compatibility_strips_attributes() {
    // An ignorable namespace that is not understood is removed before the
    // section inventory is read, which shifts every later offset.
    let xml = format!(
        r#"<w:document xmlns:w="{W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:litchi:ignorable" mc:Ignorable="x"><w:body><w:p x:id="first"><w:pPr><w:sectPr x:id="local"><w:type w:val="continuous"/><w:sectPrChange w:id="1" w:author="Ada"><w:sectPr><w:type w:val="oddPage"/></w:sectPr></w:sectPrChange></w:sectPr></w:pPr><w:r x:id="run"><w:t>One</w:t></w:r></w:p><w:p x:id="second"><w:r><w:t>Two</w:t></w:r></w:p><w:sectPr x:id="final"><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
    );
    for eager in [false, true] {
        let file = crate::open_bytes_with(
            package(&xml, None),
            &OpenOptions::new().source_mode(if eager {
                SourceMode::Eager
            } else {
                SourceMode::Auto
            }),
        )
        .unwrap();
        assert_eq!(values(&file, "/section[1]")["type"], "continuous");
        let file = put(&file, "/section[1]", "type", "nextPage");
        let file = put(&file, "/body/section[1]", "orientation", "landscape");
        let reopened = reopened(&file);
        assert_eq!(values(&reopened, "/section[1]")["type"], "nextPage");
        assert_eq!(values(&reopened, "/section[2]")["orientation"], "landscape");
        // The page turns: its width and height swap with the orientation.
        assert_eq!(values(&reopened, "/section[2]")["pageWidth"], "27.94cm");
        assert_eq!(values(&reopened, "/section[2]")["pageHeight"], "21.59cm");
        let xml = doc_xml(&file);
        for kept in [
            r#"x:id="first""#,
            r#"x:id="local""#,
            r#"x:id="final""#,
            "<w:sectPrChange",
        ] {
            assert!(xml.contains(kept), "{kept}");
        }
    }
}

#[test]
fn floating_and_embedded_objects_read_without_payloads() {
    for eager in [false, true] {
        let file = document(eager);
        let shape = values(&file, "/body/p[1]/shape[1]");
        assert_eq!(shape["geometry"], "rect");
        assert_eq!(shape["wrap"], "square");
        assert_eq!(shape["vAlign"], "bottom");
        assert_eq!(shape["hRelative"], "page");
        assert_eq!(shape["behindText"], "true");
        assert_eq!(shape["behindDoc"], "true");
        assert_eq!(shape["floating"], "true");
        let image = values(&file, "/body/p[1]/picture[1]");
        assert_eq!(image["crop"], "12.5,6,18,9");
        assert_eq!(image["floating"], "true");
        assert_eq!(image["wrap"], "topAndBottom");
        assert_eq!(image["vRelative"], "paragraph");
        assert_eq!(image["hAlign"], "left");
        assert_eq!(image["relativeHeight"], "7");
        let ole = values(&file, "/body/p[1]/ole[1]");
        assert_eq!(ole["progId"], "Excel.Sheet.12");
        assert_eq!(ole["display"], "icon");
        assert_eq!(ole["relId"], "embedded");
    }
}

#[test]
fn accept_reject_and_restore_previous_run_properties() {
    let history = r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Ada"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>base</w:t></w:r>"#;
    for eager in [false, true] {
        let file = open(&format!("<w:p>{history}{REV}</w:p><w:sectPr/>"), eager);
        assert_eq!(values(&file, "/revision[1]")["type"], "format");
        assert_eq!(
            values(&file, "/revision[2]")["date"],
            "2020-04-12T09:00:00Z"
        );
        let accepted = put(&file, "/revision[2]", "action", "accept");
        assert_eq!(values(&accepted, "/revision[2]")["type"], "del");
        let restored = reopened(&put(&accepted, "/revision[1]", "action", "reject"));
        assert_eq!(values(&restored, "/body/p[1]/r[1]")["italic"], "true");
        assert!(!values(&restored, "/body/p[1]/r[1]").contains_key("bold"));
        for (action, wanted) in [("accept", "basenew"), ("reject", "baseold")] {
            let f = file
                .set("/revision", props! {Key::wire("action")=>action})
                .unwrap();
            let f = reopened(&f);
            assert!(f.find("/revision[1]").unwrap().is_none());
            assert_eq!(
                f.get("/body/p[1]").unwrap().view().text().unwrap().unwrap(),
                wanted
            );
        }
    }
}

#[test]
fn paired_moves_follow_either_selected_wrapper() {
    let movement = r#"<w:p><w:moveFromRangeStart w:id="2" w:author="Ada" w:name="move" w:date="2020-01-01T00:00:00Z"/><w:moveFrom w:id="3" w:author="Ada"><w:r><w:delText>old</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="2"/><w:moveToRangeStart w:id="0" w:author="Ada" w:name="move" w:date="2020-01-01T00:00:00Z"/><w:moveTo w:id="1" w:author="Ada"><w:r><w:t>new</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="0"/></w:p><w:sectPr/>"#;
    let file = open(movement, false);
    for (path, action, expected) in [
        ("/revision[1]", "accept", "new"),
        ("/revision[2]", "reject", "old"),
    ] {
        let f = reopened(&put(&file, path, "action", action));
        assert!(f.find("/revision[1]").unwrap().is_none());
        assert_eq!(
            f.get("/body/p[1]").unwrap().view().text().unwrap().unwrap(),
            expected
        );
    }
}

#[test]
fn nested_control_locks_and_wrapped_run_edits_use_the_selected_owner() {
    let body = r#"<w:p><w:smartTag w:uri="u" w:element="a"><w:customXml w:uri="v" w:element="b"><w:r><w:t>same</w:t></w:r></w:customXml></w:smartTag><w:ins w:id="1" w:author="A"><w:r><w:t>same</w:t></w:r></w:ins><w:r><w:t>same</w:t></w:r></w:p><w:sdt><w:sdtPr><w:id w:val="43"/><w:text/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:sdtContent></w:sdt><w:sectPr/>"#;
    for eager in [false, true] {
        let file = open(body, eager);
        let file = put(&file, "/body/p[1]/r[1]", "text", "wrapped");
        let file = put(&file, "/body/p[1]/r[2]", "bold", "true");
        assert_eq!(values(&file, "/body/p[1]/r[2]")["bold"], "true");
        let file = put(&file, "/body/p[1]/r[2]", "text", "inserted");
        let file = put(&file, "/body/p[1]/r[3]", "text", "direct");
        assert_eq!(
            file.get("/body/p[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "wrappedinserteddirect"
        );
        assert_eq!(values(&file, "/body/sdt[1]")["type"], "text");
        let file = put(&file, "/body/sdt[1]/sdt[1]", "lock", "contentLocked");
        let file = put(&file, "/body/sdt[1]", "lock", "sdtLocked");
        let file = reopened(&file);
        assert_eq!(
            values(&file, "/body/sdt[1]/sdt[1]")["lock"],
            "contentLocked"
        );
        assert_eq!(values(&file, "/body/sdt[1]")["lock"], "sdtLocked");
        let xml = doc_xml(&file);
        let id = xml.find(r#"w:id w:val="43""#).unwrap();
        assert!(xml[id..].find("w:lock").unwrap() < xml[id..].find("w:text").unwrap());
    }
}

#[test]
fn paragraph_tab_stops_have_no_text_and_empty_paragraphs_take_a_run() {
    for eager in [false, true] {
        let file = open(
            r#"<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr></w:p><w:p/><w:sectPr/>"#,
            eager,
        );
        for path in ["/body/p[1]", "/body/p[2]"] {
            let edited = reopened(&put(&file, path, "text", "A\tB"));
            assert_eq!(
                edited.get(path).unwrap().view().text().unwrap().unwrap(),
                "A\tB"
            );
        }
    }
}

#[test]
fn read_controls_with_inherited_namespaces() {
    let xml = format!(
        r#"<w:document {NAMESPACES}><w:body><w:sdt><w:sdtPr><w14:checkbox/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt><w:sectPr/></w:body></w:document>"#
    );
    let file = crate::open_bytes(package(&xml, None)).unwrap();
    assert_eq!(values(&file, "/body/sdt[1]")["lock"], "contentLocked");
}

#[test]
fn formatting_a_wrapped_run_keeps_its_text_nodes_and_siblings() {
    let file = open(
        r#"<w:p><w:smartTag w:uri="u" w:element="n"><w:r> <w:t>same</w:t><w:t>second</w:t> </w:r><w:r><w:t>neighbor</w:t></w:r></w:smartTag></w:p><w:sectPr/>"#,
        false,
    );
    let edited = put(&file, "/body/p[1]/r[1]", "bold", "true");
    assert_eq!(
        edited
            .get("/body/p[1]/r[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "samesecond"
    );
    assert_eq!(
        edited
            .get("/body/p[1]/r[2]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "neighbor"
    );
    assert!(edited.find("/body/p[1]/r[3]").unwrap().is_none());
    assert!(!values(&edited, "/body/p[1]/r[2]").contains_key("bold"));
}

#[test]
fn implicit_section_materializes_at_the_end_of_the_body() {
    for eager in [false, true] {
        let original = open("<w:p/>", eager);
        let changed = put(&original, "/section[1]", "orientation", "portrait");
        assert_eq!(
            values(&reopened(&changed), "/body/section[1]")["orientation"],
            "portrait"
        );
        assert!(original.find("/body/section[1]").unwrap().is_none());
    }
}

#[cfg(all(feature = "equation", feature = "markdown"))]
#[test]
fn equation_cell_markdown_keeps_only_inline_tabs() {
    use crate::markdown::ToMarkdown;
    let math = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;
    let cell = |tabs: &str| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>{tabs}<w:r><w:t>A</w:t><w:tab></w:tab><w:t>B</w:t></w:r>{math}</w:p></w:tc></w:tr></w:tbl><w:sectPr/>"#
        )
    };
    let stops = r#"<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/><w:tab w:val="right" w:pos="1440"></w:tab></w:tabs></w:pPr>"#;
    let with_cell = |tabs: &str| {
        let package = litchi_docx::Package::new().unwrap();
        let mut edit = package.edit_opc();
        let main = edit
            .package()
            .main_document_part()
            .unwrap()
            .partname()
            .clone();
        edit.package_mut().get_part_mut(&main).unwrap().set_blob(
            format!(
                r#"<w:document xmlns:w="{W}"><w:body>{}</w:body></w:document>"#,
                cell(tabs)
            )
            .into_bytes(),
        );
        crate::open_bytes(edit.commit().unwrap().into_package().to_bytes().unwrap()).unwrap()
    };
    let file = with_cell(stops);
    let para = file.get("/body/tbl[1]/tr[1]/tc[1]/p[1]").unwrap();
    let pieces = para
        .as_docx()
        .unwrap()
        .as_paragraph()
        .unwrap()
        .unwrap()
        .text_and_equations()
        .unwrap();
    assert_eq!(
        pieces.first(),
        Some(&litchi_docx::TextPiece::Text("A\tB".into()))
    );
    let markdown = file.to_markdown().unwrap();
    assert!(markdown.contains('x'));
    assert_eq!(markdown, with_cell("").to_markdown().unwrap());
}

#[test]
fn revision_ids_are_readable_and_queryable() {
    let file = open(&format!("<w:p>{REV}</w:p>"), false);
    assert_eq!(values(&file, "/revision[1]")["id"], "8");
    assert_eq!(file.query("revision[id=9]").unwrap().count(), 1);
    assert!(
        file.capabilities()
            .element_named("revision")
            .unwrap()
            .property(Key::wire("id"))
            .unwrap()
            .get()
    );
}

#[test]
fn header_and_footer_objects_are_addressable_in_their_paragraphs() {
    let mut builder = litchi_docx::Builder::new().unwrap();
    let doc = builder.document().unwrap();
    doc.add_paragraph_with_text("body");
    let ns = format!(
        r#"xmlns:w="{W}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office""#
    );
    let kind = litchi_docx::header_footer::Kind::Primary;
    doc.section_mut()
        .set_header_part(
            kind,
            "head",
            format!("<w:hdr {ns}><w:p>{DRAWING}</w:p></w:hdr>"),
        )
        .unwrap();
    doc.section_mut()
        .set_footer_part(
            kind,
            "foot",
            format!("<w:ftr {ns}><w:p>{OLE}</w:p></w:ftr>"),
        )
        .unwrap();
    let f = crate::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let refs = values(&f, "/section[1]");
    for key in ["headerRef", "footerRef"] {
        assert!(refs[key].starts_with("/word/"));
        assert_eq!(refs[key], refs[&format!("{key}.default")]);
    }
    let added = reopened(&f.add("/body", crate::NewNode::wire("section")).unwrap());
    for key in ["headerRef", "footerRef"] {
        assert_eq!(values(&added, "/section[1]")[key], refs[key]);
        assert_eq!(values(&added, "/section[2]")[key], refs[key]);
    }
    assert_eq!(f.query("ole").unwrap().count(), 0);
    assert_eq!(f.query("shape").unwrap().count(), 0);
    assert_eq!(values(&f, "/header[1]/p[1]/shape[1]")["name"], "Box");
    assert_eq!(
        values(&f, "/footer[1]/p[1]/ole[1]")["progId"],
        "Excel.Sheet.12"
    );
}

#[test]
fn orientation_completes_implicit_and_partial_geometry_and_preserves_a_repeat() {
    for eager in [false, true] {
        for body in ["<w:p/>", "<w:p/><w:sectPr><w:pgSz/></w:sectPr>"] {
            let changed = reopened(&put(
                &open(body, eager),
                "/section[1]",
                "orientation",
                "landscape",
            ));
            let layout = values(&changed, "/section[1]");
            assert_eq!(
                (layout["pageWidth"].as_str(), layout["pageHeight"].as_str()),
                ("27.94cm", "21.59cm")
            );
        }
        let f = open(
            r#"<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p><w:p/><w:sectPr/>"#,
            eager,
        );
        let mixed = open("<w:p/>", eager)
            .set(
                "/section[1]",
                props! {
                    Key::wire("orientation") => "landscape", Key::wire("pageWidth") => "12in"
                },
            )
            .unwrap();
        let layout = values(&reopened(&mixed), "/section[1]");
        assert_eq!(
            (layout["pageWidth"].as_str(), layout["pageHeight"].as_str()),
            ("30.48cm", "21.59cm")
        );
        let a4 = put(&f, "/section[2]", "orientation", "landscape");
        assert_eq!(
            values(&a4, "/section[2]")["pageWidth"],
            values(&f, "/section[1]")["pageHeight"]
        );
        let f = open(
            r#"<w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840" w:orient="landscape"/></w:sectPr>"#,
            eager,
        );
        assert_eq!(
            put(&f, "/section[1]", "orientation", "landscape")
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
    }
}

#[test]
fn paragraph_mark_dispositions_merge_only_adjacent_paragraphs_of_the_same_story() {
    for kind in ["ins", "del"] {
        let body = format!(
            r#"<w:tbl><w:tr><w:tc><w:p><w:pPr><w:jc w:val="left"/><w:rPr><w:{kind} w:id="2" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>first</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>second</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>next cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/>"#
        );
        for action in ["accept", "reject"] {
            let f = reopened(&put(&open(&body, false), "/revision[1]", "action", action));
            let merged = (kind == "ins") == (action == "reject");
            let p = f.get("/body/tbl[1]/tr[1]/tc[1]/p[1]").unwrap();
            assert_eq!(
                p.view().text().unwrap().unwrap(),
                if merged { "firstsecond" } else { "first" }
            );
            assert_eq!(
                f.find("/body/tbl[1]/tr[1]/tc[1]/p[2]").unwrap().is_none(),
                merged
            );
            assert!(f.find("/revision[1]").unwrap().is_none());
            assert_eq!(values(&f, "/body/tbl[1]/tr[1]/tc[1]/p[1]")["align"], "left");
        }
    }
}

#[test]
fn whole_paragraph_dispositions_keep_the_survivors_properties_and_identity() {
    for (kind, text_tag, action, properties) in [
        (
            "del",
            "delText",
            "accept",
            r#"<w:pStyle w:val="Heading1"/><w:jc w:val="center"/>"#,
        ),
        (
            "ins",
            "t",
            "reject",
            r#"<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr>"#,
        ),
    ] {
        let removed = format!(
            r#"<w:p w:rsidR="11111111"><w:pPr><w:numPr><w:numId w:val="9"/></w:numPr><w:rPr><w:{kind} w:id="1" w:author="A"/></w:rPr></w:pPr><w:{kind} w:id="2" w:author="A"><w:r><w:{text_tag}>Removed</w:{text_tag}></w:r></w:{kind}></w:p>"#
        );
        let survivor = format!(
            r#"<w:p w:rsidR="22222222"><w:pPr>{properties}</w:pPr><w:r><w:t>Surviving paragraph</w:t></w:r></w:p>"#
        );
        for eager in [false, true] {
            let file = open(&format!("{removed}{survivor}<w:sectPr/>"), eager);
            let result = reopened(&put(&file, "/revision", "action", action));
            let xml = doc_xml(&result);
            assert!(xml.contains(&survivor), "{xml}");
            assert!(!xml.contains("11111111") && !xml.contains(r#"w:numId w:val="9""#));
            assert!(result.find("/body/p[2]").unwrap().is_none());
            assert_eq!(result.query("revision").unwrap().count(), 0);
        }
    }
}

#[test]
fn deleting_a_mark_preserves_an_unreviewed_deletion_before_the_survivor() {
    let prefix = r#"<w:p><w:pPr><w:numPr><w:numId w:val="9"/></w:numPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:del w:id="2" w:author="B"><w:r><w:delText xml:space="preserve">Before </w:delText></w:r></w:del></w:p>"#;
    let survivor = r#"<w:p w:rsidR="22222222"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>heading</w:t></w:r></w:p>"#;
    let file = open(&format!("{prefix}{survivor}<w:sectPr/>"), false);
    let merged = reopened(&put(&file, "/revision[1]", "action", "accept"));
    let xml = doc_xml(&merged);
    assert!(
        xml.contains(
            r#"<w:p w:rsidR="22222222"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:del"#
        ),
        "{xml}"
    );
    assert!(!xml.contains("<w:numPr>"));
    assert_eq!(merged.query("revision").unwrap().count(), 1);
    let restored = reopened(&put(&merged, "/revision[1]", "action", "reject"));
    assert_eq!(restored.text().unwrap(), "Before heading");
}

#[test]
fn merged_paragraphs_keep_inline_anchors_and_the_first_occupied_paragraph() {
    let prefix = r#"<w:p xmlns:ext="urn:range" w:rsidR="11111111"><w:pPr><w:pStyle w:val="Erased"/><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:bookmarkStart w:id="10" w:name="here" ext:flag="keep"/><w:r><w:rPr><w:b/></w:rPr><w:t><![CDATA[]]></w:t></w:r></w:p>"#;
    let tail = r#"<w:p><w:pPr><w:pStyle w:val="Tail"/><w:rPr><w:i/></w:rPr></w:pPr><w:r><w:t>Tail</w:t></w:r><w:bookmarkEnd w:id="10"/></w:p>"#;
    for content in [
        r#"<w:r><w:tab/></w:r>"#,
        r#"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#,
        DRAWING,
    ] {
        let middle = format!(
            r#"<w:p w:rsidR="22222222"><w:pPr><w:pStyle w:val="Middle"/><w:rPr><w:del w:id="2" w:author="A"/></w:rPr></w:pPr>{content}</w:p>"#
        );
        let file = open(&format!("{prefix}{middle}{tail}<w:sectPr/>"), false);
        let reviewed = reopened(&put(&file, "/revision", "action", "accept"));
        let xml = doc_xml(&reviewed);
        assert!(xml.contains(r#"<w:p w:rsidR="22222222">"#), "{xml}");
        assert!(xml.contains(r#"<w:pStyle w:val="Middle"/><w:rPr><w:i/></w:rPr>"#));
        assert!(!xml.contains(r#"w:val="Erased""#) && !xml.contains(r#"w:val="Tail""#));
        assert!(xml.contains(r#"xmlns:ext="urn:range""#) && xml.contains(r#"ext:flag="keep""#));
        assert!(xml.contains(content) && xml.contains(r#"<w:bookmarkEnd w:id="10"/>"#));
        assert!(reviewed.find("/body/p[2]").unwrap().is_none());
    }
}

#[test]
fn retained_anchors_keep_their_namespace_in_a_self_closing_survivor() {
    let body = r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:bookmarkStart w:id="10" w:name="here" a:flag="keep"/><w:bookmarkEnd w:id="10"/></w:p><w:p xmlns:a="urn:other" w:rsidR="22222222"/><w:sectPr/>"#;
    let reviewed = reopened(&put(&open(body, true), "/revision", "action", "accept"));
    let xml = doc_xml(&reviewed);
    let anchor = xml
        .split_once("<w:bookmarkStart")
        .unwrap()
        .1
        .split_once("/>")
        .unwrap()
        .0;
    assert!(
        anchor.contains(r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#),
        "{xml}"
    );
    assert!(xml.contains(r#"<w:p xmlns:a="urn:other" w:rsidR="22222222">"#));
}

#[test]
fn table_structural_dispositions_preserve_unselected_rows_and_cells() {
    let para = |v: &str| format!("<w:p><w:r><w:t>{v}</w:t></w:r></w:p>");
    let cell = |k: &str, id: u8, t: &str| {
        format!(
            r#"<w:tc><w:tcPr><w:{k} w:id="{id}" w:author="Ada"/></w:tcPr>{}</w:tc>"#,
            para(t)
        )
    };
    let row = |k: &str, id: u8, t: &str| {
        format!(
            r#"<w:tr><w:trPr><w:{k} w:id="{id}" w:author="Ada"/></w:trPr><w:tc>{}</w:tc></w:tr>"#,
            para(t)
        )
    };
    let body = format!(
        "<w:tbl>{}{}<w:tr>{}{}</w:tr></w:tbl><w:sectPr/>",
        row("ins", 1, "added row"),
        row("del", 2, "lost row"),
        cell("cellIns", 3, "added cell"),
        cell("cellDel", 4, "lost cell")
    );
    let f = open(&body, false);
    for (action, kept, lost) in [("accept", "added", "lost"), ("reject", "lost", "added")] {
        let out = reopened(&put(&f, "/revision", "action", action));
        let text = out.text().unwrap();
        assert!(text.contains(&format!("{kept} cell")) && text.contains(&format!("{kept} row")));
        assert!(!text.contains(lost));
        assert!(out.find("/revision[1]").unwrap().is_none());
    }
    let f = open(
        r#"<w:tbl><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:cellMerge w:id="1" w:author="A" w:vMerge="rest" w:vMergeOrig="cont"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr/>"#,
        true,
    );
    for (action, wanted) in [("accept", "restart"), ("reject", "continue")] {
        let doc = doc_xml(&put(&f, "/revision[1]", "action", action));
        assert!(doc.contains(&format!(r#"w:val="{wanted}""#)), "{doc}");
        assert!(!doc.contains("cellMerge"));
    }
}

#[test]
fn mixed_table_content_format_and_moves_can_be_reviewed_one_at_a_time_or_together() {
    let p = r#"<w:p><w:pPr><w:keepNext/><w:pPrChange w:id="1" w:author="A"><w:pPr><w:keepLines/></w:pPr></w:pPrChange></w:pPr><w:ins w:id="2" w:author="A"><w:r><w:t>insert</w:t></w:r></w:ins><w:moveFromRangeStart w:id="5" w:name="m" w:author="A" w:date="2020-01-01T00:00:00Z"/><w:moveFrom w:id="5" w:author="A"><w:r><w:delText>from</w:delText></w:r></w:moveFrom><w:moveFromRangeEnd w:id="5"/><w:moveToRangeStart w:id="5" w:name="m" w:author="A" w:date="2020-01-01T00:00:00Z"/><w:moveTo w:id="5" w:author="A"><w:r><w:t>to</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="5"/></w:p>"#;
    let f = open(
        &format!("<w:tbl><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl><w:sectPr/>"),
        false,
    );
    let content = put(&f, "/revision[2]", "action", "accept");
    assert_eq!(content.query("revision").unwrap().count(), 3);
    let moved = put(&f, "/revision[3]", "action", "reject");
    assert_eq!(moved.query("revision").unwrap().count(), 2);
    assert!(doc_xml(&moved).contains("<w:t>from</w:t>"));
    for (action, wanted) in [("reject", "from"), ("accept", "insertto")] {
        let result = reopened(&put(&f, "/revision", "action", action));
        assert_eq!(result.text().unwrap(), wanted);
        assert!(result.find("/revision[1]").unwrap().is_none());
    }
}

#[test]
fn numbering_insert_and_cached_listnum_review_use_the_correct_owner() {
    let body = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins w:id="1" w:author="A"/></w:numPr></w:pPr><w:r><w:fldChar w:fldCharType="begin"><w:numberingChange w:id="2" w:author="A" w:original="1."/></w:fldChar></w:r><w:r><w:instrText> LISTNUM </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:sectPr/>"#;
    for (action, num, label) in [("accept", true, "2."), ("reject", false, "1.")] {
        let f = reopened(&put(&open(body, true), "/revision", "action", action));
        let xml = doc_xml(&f);
        assert_eq!(xml.contains("<w:numPr>"), num);
        assert!(xml.contains(&format!("<w:t>{label}</w:t>")));
        assert!(!xml.contains("numberingChange"));
    }
}

#[test]
fn tracked_documents_allow_review_and_keep_protection_for_ordinary_writes() {
    let mut builder = litchi_docx::Package::new().unwrap().edit_opc();
    let main = builder
        .package()
        .main_document_part()
        .unwrap()
        .partname()
        .clone();
    builder.package_mut().get_part_mut(&main).unwrap().set_blob(
        format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:p>{REV}</w:p><w:sectPr/></w:body></w:document>"#
        )
        .into_bytes(),
    );
    let settings = litchi_opc::PackURI::new("/word/settings.xml").unwrap();
    for protected in [false, true] {
        let mut edit = builder.clone();
        let protection = if protected {
            r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#
        } else {
            ""
        };
        edit.package_mut()
            .get_part_mut(&settings)
            .unwrap()
            .set_blob(
                format!(
                    r#"<w:settings xmlns:w="{W}"><w:trackRevisions/>{protection}</w:settings>"#
                )
                .into_bytes(),
            );
        let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = crate::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
            assert_eq!(
                file.set("/body/p[1]", props! {Key::wire("align")=>"center"})
                    .unwrap_err()
                    .code(),
                crate::Code::DocumentProtected
            );
            let reviewed = file.set("/revision", props! {Key::wire("action")=>"accept"});
            if protected {
                assert_eq!(reviewed.unwrap_err().code(), crate::Code::DocumentProtected);
            } else {
                assert!(
                    reopened(&reviewed.unwrap())
                        .find("/revision[1]")
                        .unwrap()
                        .is_none()
                );
            }
        }
    }
}

#[test]
fn snapshot_annotations_are_not_live_and_numbering_history_restores_the_old_id() {
    let body = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/><w:numberingChange w:id="1" w:author="A"/></w:numPr><w:rPr><w:rPrChange w:id="2" w:author="A"><w:rPr><w:ins w:id="3" w:author="A"/><w:i/></w:rPr></w:rPrChange></w:rPr><w:pPrChange w:id="4" w:author="A"><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="5"/><w:ins w:id="6" w:author="A"/></w:numPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>first</w:t></w:r></w:p><w:p><w:r><w:t>second</w:t></w:r></w:p><w:sectPr/>"#;
    for eager in [false, true] {
        let file = open(body, eager);
        assert_eq!(file.query("revision").unwrap().count(), 3);
        let one = put(&file, "/revision[1]", "action", "reject");
        assert_eq!(one.query("revision").unwrap().count(), 2);
        assert!(!doc_xml(&one).contains(r#"<w:numId w:val="4""#));
        let all = reopened(&put(&file, "/revision", "action", "reject"));
        assert_eq!(all.query("revision").unwrap().count(), 0);
        assert!(doc_xml(&all).contains(r#"<w:numId w:val="5""#));
        assert!(all.find("/body/p[2]").unwrap().is_some());
    }
}

#[test]
fn literal_bullet_numbering_history_keeps_the_matching_current_instance() {
    let mut package = litchi_docx::Package::new().unwrap().edit_opc();
    let main = package
        .package()
        .main_document_part()
        .unwrap()
        .partname()
        .clone();
    let document = format!(
        r#"<w:document xmlns:w="{W}"><w:body><w:p><w:pPr><w:numPr><w:numId w:val="1"/><w:numberingChange w:id="0" w:author="A" w:original="•"/></w:numPr></w:pPr></w:p><w:sectPr/></w:body></w:document>"#
    );
    package
        .package_mut()
        .get_part_mut(&main)
        .unwrap()
        .set_blob(document.into_bytes());
    let part = litchi_opc::PackURI::new("/word/numbering.xml").unwrap();
    let numbering = format!(
        r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
    );
    package
        .package_mut()
        .get_part_mut(&part)
        .unwrap()
        .set_blob(numbering.into_bytes());
    let file =
        crate::open_bytes(package.commit().unwrap().into_package().to_bytes().unwrap()).unwrap();
    let result = reopened(&put(&file, "/revision", "action", "reject"));
    assert!(doc_xml(&result).contains(r#"<w:numId w:val="1"/>"#));
    assert_eq!(result.query("revision").unwrap().count(), 0);
}

#[test]
fn combined_dispositions_restore_cell_and_list_properties_once() {
    let num = r#"<w:p><w:pPr><w:numPr><w:numId w:val="3"/><w:ins w:id="1" w:author="A"/></w:numPr><w:pPrChange w:id="2" w:author="A"><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:pPrChange></w:pPr></w:p>"#;
    for previous in ["", r#"<w:vMerge w:val="restart"/>"#] {
        let table = format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/><w:cellMerge w:id="3" w:author="A" w:vMerge="rest" w:vMergeOrig="cont"/><w:tcPrChange w:id="4" w:author="A"><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{previous}<w:shd w:val="clear"/></w:tcPr></w:tcPrChange></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
        );
        let file = open(&format!("{num}{table}<w:sectPr/>"), false);
        for (action, id, merge) in [("accept", 3, "restart"), ("reject", 2, "continue")] {
            let out = reopened(&put(&file, "/revision", "action", action));
            let xml = doc_xml(&out);
            assert_eq!(out.query("revision").unwrap().count(), 0);
            assert!(xml.contains(&format!(r#"<w:numId w:val="{id}""#)));
            assert_eq!(xml.matches("<w:vMerge").count(), 1);
            let at = xml.find("<w:vMerge").unwrap();
            assert!(xml[at..].split_once("/>").unwrap().0.contains(merge));
            if action == "reject" {
                assert!(xml.find("<w:tcW").unwrap() < at && at < xml.find("<w:shd").unwrap());
            }
        }
    }
}

#[test]
fn independently_tracked_complex_field_delimiters_require_a_complete_removal() {
    let mut runs = String::new();
    for (i, boundary) in ["begin", "separate", "end"].iter().enumerate() {
        runs.push_str(&format!(r#"<w:ins w:id="{i}" w:author="A"><w:r><w:fldChar w:fldCharType="{boundary}"/></w:r></w:ins>"#));
    }
    let file = open(&format!("<w:p>{runs}</w:p><w:sectPr/>"), true);
    let err = file
        .set("/revision[1]", props! {Key::wire("action")=>"reject"})
        .unwrap_err();
    assert_eq!(err.code(), crate::Code::UnsupportedCapability);
    assert!(err.message().contains("Insert") && err.message().contains("complex field"));
    let rejected = reopened(&put(&file, "/revision", "action", "reject"));
    assert_eq!(rejected.query("revision").unwrap().count(), 0);
    assert!(!doc_xml(&rejected).contains("fldChar"));
}

#[test]
fn transitional_numbering_cache_restores_only_a_matching_list_instance() {
    let mut package = litchi_docx::Package::new().unwrap().edit_opc();
    let main = package
        .package()
        .main_document_part()
        .unwrap()
        .partname()
        .clone();
    let body = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/><w:numberingChange w:id="2" w:author="A" w:original="%1:1:0:."/></w:numPr></w:pPr></w:p><w:sectPr/>"#;
    package.package_mut().get_part_mut(&main).unwrap().set_blob(
        format!(r#"<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>"#).into_bytes(),
    );
    let part = litchi_opc::PackURI::new("/word/numbering.xml").unwrap();
    let template = |format: &str, id: u8| {
        format!(
            r#"<w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{format}"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#
        )
    };
    let numbering = format!(
        r#"<w:numbering xmlns:w="{W}">{}{}<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num></w:numbering>"#,
        template("decimal", 1),
        template("upperRoman", 2)
    );
    package
        .package_mut()
        .get_part_mut(&part)
        .unwrap()
        .set_blob(numbering.into_bytes());
    let file =
        crate::open_bytes(package.commit().unwrap().into_package().to_bytes().unwrap()).unwrap();
    for (action, wanted) in [("reject", "1"), ("accept", "2")] {
        let result = reopened(&put(&file, "/revision", "action", action));
        let xml = doc_xml(&result);
        let id = xml
            .split("<w:numId")
            .nth(1)
            .unwrap()
            .split('>')
            .next()
            .unwrap();
        assert!(id.contains(&format!(r#"w:val="{wanted}""#)), "{xml}");
        assert_eq!(result.query("revision").unwrap().count(), 0);
    }
}

#[test]
fn invalid_section_assignments_keep_their_property_and_leave_the_source_intact() {
    let equal = r#"<w:p/><w:sectPr><w:cols w:num="1"/></w:sectPr>"#;
    let unequal = r#"<w:p/><w:sectPr><w:cols w:equalWidth="0" w:num="3"><w:col w:w="2000" w:space="200"/><w:col w:w="2200" w:space="200"/><w:col w:w="2400"/></w:cols></w:sectPr>"#;
    for eager in [false, true] {
        for (body, key, value) in [
            (equal, "pageWidth", "0"),
            (equal, "pageHeight", "24in"),
            (equal, "columns.equalWidth", "false"),
            (unequal, "columns", "2"),
        ] {
            let f = open(body, eager);
            let before = f.to_bytes().unwrap();
            let error = f
                .set("/section[1]", props! {Key::wire(key) => value})
                .unwrap_err();
            assert_eq!(error.code(), crate::Code::InvalidValue, "{key}: {error}");
            assert_eq!(error.property().unwrap().as_str(), key);
            assert_eq!(f.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn an_unsupported_move_in_a_table_names_the_revision_and_fails_atomically() {
    let body = r#"<w:tbl><w:tr><w:tc><w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr/></w:pPrChange></w:pPr><w:moveTo w:id="2" w:author="A"><w:r><w:t>text</w:t></w:r></w:moveTo></w:p></w:tc></w:tr></w:tbl><w:sectPr/>"#;
    for eager in [false, true] {
        let file = open(body, eager);
        let before = file.to_bytes().unwrap();
        for path in ["/revision[2]", "/revision"] {
            for action in ["accept", "reject"] {
                let err = file
                    .set(path, props! {Key::wire("action") => action})
                    .unwrap_err();
                assert_eq!(err.code(), crate::Code::UnsupportedCapability);
                assert!(err.to_string().contains("move"), "{err}");
                assert_eq!(file.to_bytes().unwrap(), before);
            }
        }
        assert_eq!(
            put(&file, "/revision[1]", "action", "accept")
                .query("revision")
                .unwrap()
                .count(),
            1
        );
    }
}

#[test]
fn protected_cell_reports_the_first_change_before_any_later_error() {
    let mut builder = litchi_docx::Package::new().unwrap().edit_opc();
    let main = builder
        .package()
        .main_document_part()
        .unwrap()
        .partname()
        .clone();
    let table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    builder.package_mut().get_part_mut(&main).unwrap().set_blob(
        format!(
            r#"<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>p1</w:t></w:r></w:p>{table}{table}<w:sectPr/></w:body></w:document>"#
        )
        .into_bytes(),
    );
    let settings = litchi_opc::PackURI::new("/word/settings.xml").unwrap();
    builder.package_mut().get_part_mut(&settings).unwrap().set_blob(
        format!(r#"<w:settings xmlns:w="{W}"><w:documentProtection w:edit="readOnly" w:enforcement="1"/></w:settings>"#).into_bytes(),
    );
    let bytes = builder.commit().unwrap().into_package().to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            crate::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
        // An unchanged cell must not split a subsequent paragraph run.
        // The two text changes cancel before publication.
        let items = crate::batch::from_bytes(
            br#"[
                {"command":"set","path":"/body/tbl[1]/tr[1]/tc[1]","props":{"text":"cell"}},
                {"command":"set","path":"/body/p[1]","props":{"text":"temporary"}},
                {"command":"set","path":"/body/p[1]","props":{"text":"p1"}}
            ]"#,
            &crate::batch::SourceLimits::default(),
        )
        .unwrap();
        let cancelled = file.batch(items, crate::BatchMode::Atomic).unwrap();
        assert!(cancelled.patch().is_noop());
        assert_eq!(cancelled.file().to_bytes().unwrap(), bytes);
        for (first, second, index) in [
            ("cell", "new", 1),
            ("new", "x\ty", 0),
            ("new", "x\u{1}y", 0),
        ] {
            let items = [first, second].into_iter().enumerate().map(|(i, text)| {
                let mut item = crate::BatchItem::new("set");
                item.path = Some(format!("/body/tbl[{}]/tr[1]/tc[1]", i + 1).into());
                item.props = Some(crate::Props::from_wire([("text", text)]));
                item
            });
            let error = file.batch(items, crate::BatchMode::Atomic).unwrap_err();
            assert_eq!(error.code(), crate::Code::DocumentProtected);
            assert_eq!(error.item(), Some(index));
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn bookmark_ends_close_only_open_starts_in_story_order() {
    use crate::NewNode;
    for eager in [false, true] {
        let file = open(
            r#"<w:p/><w:p><w:bookmarkStart w:id="2" w:name="A"/><w:bookmarkStart w:id="3" w:name="A"/></w:p><w:p><w:r><w:t>keep</w:t></w:r></w:p>"#,
            eager,
        );
        let end = || NewNode::wire("bookmarkEnd").prop(Key::wire("name"), "A");
        assert!(file.add("/body/p[1]", end()).is_err());
        let one = file.add("/body/p[3]", end()).unwrap();
        assert_eq!(values(&one, "/bookmarkEnd[1]")["id"], "3");
        assert!(
            one.add(
                "/body/p[3]",
                NewNode::wire("bookmarkEnd").prop(Key::wire("id"), 3)
            )
            .is_err()
        );
        let two = reopened(&one.add("/body/p[3]", end()).unwrap());
        assert_eq!(values(&two, "/body/p[3]/bookmarkEnd[2]")["id"], "2");
        assert_eq!(two.query("bookmarkEnd").unwrap().count(), 2);
        assert!(two.add("/body/p[3]", end()).is_err());
        assert_eq!(two.query("bookmarkEnd[id=3]").unwrap().count(), 1);
        let removed = two
            .remove(crate::path::raw::path("/bookmarkEnd[@id=3]").unwrap())
            .unwrap();
        assert_eq!(removed.text().unwrap(), file.text().unwrap());
        assert_eq!(values(&removed, "/bookmarkEnd[1]")["id"], "2");
        assert!(doc_xml(&removed).contains(r#"<w:bookmarkStart w:id="3""#));
        let repaired = removed.add("/body/p[3]", end()).unwrap();
        assert_eq!(values(&repaired, "/bookmarkEnd[2]")["id"], "3");
    }
}

#[test]
fn range_markers_require_an_existing_paragraph() {
    let file = open(
        r#"<w:p><w:bookmarkStart w:id="6" w:name="here"/></w:p><w:tbl><w:tr><w:tc><w:p><x:bookmarkEnd xmlns:x="urn:foreign" w:id="6"/></w:p></w:tc></w:tr></w:tbl>"#,
        false,
    );
    let before = file.to_bytes().unwrap();
    for parent in ["/body", "/body/tbl[1]/tr[1]/tc[1]"] {
        for (kind, id) in [("bookmarkEnd", 6), ("permStart", 7), ("permEnd", 8)] {
            let node = crate::NewNode::wire(kind).prop(Key::wire("id"), id);
            let error = file.add(parent, node).unwrap_err();
            assert_eq!(error.code(), crate::Code::UnsupportedCapability);
            assert!(error.message().contains("under an existing paragraph"));
        }
    }
    assert_eq!(file.to_bytes().unwrap(), before);
    let added = file
        .add(
            "/body/tbl[1]/tr[1]/tc[1]/p[1]",
            crate::NewNode::wire("bookmarkEnd").prop(Key::wire("name"), "here"),
        )
        .unwrap();
    assert_eq!(values(&added, "/bookmarkEnd[1]")["id"], "6");
    assert_eq!(
        added.get(&added.path).unwrap().path().to_string(),
        "/body/tbl[1]/tr[1]/tc[1]/p[1]/bookmarkEnd[1]"
    );
}

#[test]
fn permission_markers_retain_foreign_attributes_and_validate_ids() {
    use crate::NewNode;
    let file = open(
        r#"<w:p><w:permStart xmlns:z="urn:other" z:ed="keep" w:id="7" w:ed="you"/></w:p><w:p/>"#,
        false,
    );
    let original = file.to_bytes().unwrap();
    let start = "/body/p[1]/permStart[1]";
    assert_eq!(
        file.get(crate::path::raw::path("/body/p[1]/permStart[@id=7]").unwrap())
            .unwrap()
            .path()
            .to_string(),
        start
    );
    assert_eq!(values(&file, start)["ed"], "you");
    assert_eq!(file.to_bytes().unwrap(), original);
    assert!(file.set(start, props! {Key::wire("id") => 3}).is_err());
    assert!(
        file.set(start, props! {Key::wire("colFirst") => 0})
            .is_err()
    );
    let changed = put(&file, start, "ed", "a&b");
    assert!(doc_xml(&changed).contains(r#"z:ed="keep""#));
    let marker = |kind: &'static str, id: i64| NewNode::wire(kind).prop(Key::wire("id"), id);
    assert!(changed.add("/body/p[2]", marker("permEnd", 8)).is_err());
    assert!(changed.add("/body/p[2]", marker("permStart", 7)).is_err());
    let closed = reopened(&changed.add("/body/p[2]", marker("permEnd", 7)).unwrap());
    assert_eq!(values(&closed, start)["ed"], "a&b");
    assert_eq!(values(&closed, "/body/p[2]/permEnd[1]")["id"], "7");
    let end = "/body/p[2]/permEnd[1]";
    let without_start = reopened(&closed.remove(start).unwrap());
    assert_eq!(values(&without_start, end)["id"], "7");
    let repaired = without_start
        .add("/body/p[1]", marker("permStart", 7))
        .unwrap();
    assert_eq!(values(&repaired, start)["id"], "7");
    let without_end = reopened(
        &closed
            .remove(crate::path::raw::path("/body/p[2]/permEnd[@id=7]").unwrap())
            .unwrap(),
    );
    assert_eq!(values(&without_end, start)["ed"], "a&b");
    let repaired = without_end.add("/body/p[2]", marker("permEnd", 7)).unwrap();
    assert_eq!(values(&repaired, end)["id"], "7");
    let removed = without_end.remove(start).unwrap();
    assert!(!doc_xml(&removed).contains("w:perm"));
    let added = removed
        .add(
            "/body/p[1]",
            marker("permStart", 8)
                .prop(Key::wire("edGrp"), "everyone")
                .prop(Key::wire("colFirst"), 0)
                .prop(Key::wire("colLast"), 2),
        )
        .unwrap();
    let props = values(&added, "/body/p[1]/permStart[1]");
    assert_eq!(props["edGrp"], "everyone");
    assert_eq!(props["colFirst"], "0");
    assert_eq!(props["colLast"], "2");
    assert!(
        added
            .set(start, props! {Key::wire("colFirst") => 3})
            .is_err()
    );
    let narrowed = put(&added, start, "colFirst", "1");
    assert_eq!(values(&narrowed, start)["colFirst"], "1");
    assert!(
        added
            .add(
                "/body/p[1]",
                marker("permStart", 9).prop(Key::wire("edGrp"), "nobody")
            )
            .is_err()
    );
}

#[test]
fn positional_tabs_are_distinct_from_tab_stops_and_keep_mixed_run_content() {
    use crate::{NewNode, Placement};
    let file = open(
        r#"<w:p><w:r><w:t>A</w:t><w:ptab w:alignment="left" w:leader="dot" w:relativeTo="indent" w:extra="x"></w:ptab><w:t>B</w:t></w:r></w:p>"#,
        true,
    );
    let path = "/body/p[1]/ptab[1]";
    let f = reopened(&put(&file, path, "align", "center"));
    assert_eq!(values(&f, path)["relativeTo"], "indent");
    assert!(doc_xml(&f).contains(r#"w:extra="x""#));
    assert!(doc_xml(&f).contains(r#"w:alignment="center""#));
    let f = f.remove(path).unwrap();
    assert_eq!(f.text().unwrap().trim(), "AB");
    let tab = || NewNode::wire("positionaltab").prop(Key::wire("alignment"), "right");
    let f = f
        .add(
            "/body/p[1]",
            tab().at(Placement::before("/body/p[1]/r[1]").unwrap()),
        )
        .unwrap();
    assert_eq!(values(&f, path)["relativeTo"], "margin");
    assert_eq!(values(&f, path)["leader"], "none");
    assert_eq!(f.query("ptab").unwrap().count(), 1);
    assert!(f.add("/body/p[1]", NewNode::wire("ptab")).is_err());
    assert!(f.set(path, props! {Key::wire("leader")=>"heavy"}).is_err());
    let header = f
        .add("/", NewNode::wire("header").prop(Key::wire("text"), "Top"))
        .unwrap();
    let with_tab = header.add("/header[1]/p[1]", tab()).unwrap();
    let header_tab = "/header[1]/p[1]/ptab[1]";
    let changed = reopened(&put(&with_tab, header_tab, "leader", "middleDot"));
    assert_eq!(values(&changed, header_tab)["leader"], "middleDot");
    assert!(changed.remove(header_tab).unwrap().get(header_tab).is_err());
}

#[test]
fn marker_refusals_name_the_paragraph_and_reason() {
    use crate::{Code, NewNode};
    let file = open(
        r#"<w:p/><w:p><w:bookmarkStart w:id="3" w:name="here"/><w:bookmarkEnd w:id="3"/></w:p><w:p/>"#,
        false,
    );
    let path = "/body/p[3]";
    for (kind, id, reason) in [
        ("bookmarkEnd", 3, "already has an end"),
        ("permEnd", 7, "open start"),
        ("bookmarkEnd", 8, "open start"),
    ] {
        let err = file
            .add(path, NewNode::wire(kind).prop(Key::wire("id"), id))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert!(
            err.message().contains(path) && err.message().contains(reason),
            "{err}"
        );
    }
    let xml =
        format!(r#"<document xmlns="{W}"><body><p/><p><permStart id="7"/></p></body></document>"#);
    let unprefixed = crate::open_bytes(package(&xml, None)).unwrap();
    let err = unprefixed
        .set(
            "/body/p[2]/permStart[1]",
            props! { Key::wire("ed") => "Bob" },
        )
        .unwrap_err();
    assert!(
        err.message().contains("/body/p[2]") && err.message().contains("prefixed"),
        "{err}"
    );
}

#[test]
fn marker_numbers_fit_word_and_permission_ids_are_unique_across_stories() {
    use crate::{Code, NewNode};
    let limit = i64::from(i32::MAX);
    let file = open(
        r#"<w:p/><w:p><w:bookmarkStart w:id="2147483648" w:name="large"/></w:p><w:sectPr/>"#,
        true,
    );
    let path = "/body/p[2]";
    for kind in ["bookmarkEnd", "permStart", "permEnd"] {
        let err = file
            .add(path, NewNode::wire(kind).prop(Key::wire("id"), limit + 1))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert!(err.message().contains("2147483647"), "{err}");
    }
    assert!(
        file.add(
            path,
            NewNode::wire("bookmarkEnd").prop(Key::wire("name"), "large")
        )
        .is_err()
    );
    let start = |id: i64| NewNode::wire("permStart").prop(Key::wire("id"), id);
    let file = file
        .add(
            path,
            start(limit)
                .prop(Key::wire("colFirst"), 0)
                .prop(Key::wire("colLast"), limit),
        )
        .unwrap();
    for key in ["colFirst", "colLast"] {
        let err = file
            .set("/body/p[2]/permStart[1]", props! {Key::wire(key)=>limit+1})
            .unwrap_err();
        assert!(err.message().contains("2147483647"), "{err}");
    }
    let file = file
        .add(
            "/",
            NewNode::wire("header").prop(Key::wire("text"), "Header"),
        )
        .unwrap();
    let header = "/header[1]/p[1]";
    let err = file.add(header, start(limit)).unwrap_err();
    assert!(
        err.message().contains(header) && err.message().contains("already in use"),
        "{err}"
    );
    assert!(
        file.add(
            header,
            NewNode::wire("permEnd").prop(Key::wire("id"), limit)
        )
        .is_err()
    );
    let file = file.add(header, start(1)).unwrap();
    let err = file.add(path, start(1)).unwrap_err();
    assert!(
        err.message().contains(path) && err.message().contains("already in use"),
        "{err}"
    );
    assert!(
        file.add(header, NewNode::wire("permEnd").prop(Key::wire("id"), 1))
            .is_ok()
    );
}

#[test]
fn word_form_fields_keep_defaults_and_update_results() {
    let bytes = std::fs::read(
        super::test_data().join("microsoft-office/word/word-legacy-form-unprotected.docx"),
    )
    .unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            crate::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
        assert_eq!(file.query("formfield").unwrap().count(), 3);
        let check = "/formfield[@name=FixtureCheck010]";
        assert_eq!(values(&file, check)["checked"], "true");
        assert_eq!(file.to_bytes().unwrap(), bytes);
        let file = reopened(&put(&file, check, "checked", "false"));
        let state = values(&file, "/formfield[2]");
        assert_eq!(state["default"], "true");
        assert_eq!(state["checked"], "false");
        assert_eq!(state["text"], "");
        assert_eq!(
            file.get(check).unwrap().view().text().unwrap().as_deref(),
            Some("")
        );
        assert!(!doc_xml(&file).contains(['☐', '☒']));
        let file = put(&file, "/formfield[FixtureText010]", "name", "Message");
        let file = reopened(&put(&file, "/formfield[Message]", "text", "A & <B>"));
        let text = values(&file, "/formfield[1]");
        assert_eq!(text["text"], "A & <B>");
        assert_eq!(text["default"], "FORM_VALUE_010");
        assert_eq!(text["enabled"], "true");
        assert_eq!(text["hasFormFieldData"], "true");
        assert!(doc_xml(&file).contains("HELP_TEXT_010"));
        assert!(file.get("/bookmark[@name=Message]").is_ok());
        let drop = "/formfield[3]";
        let file = reopened(&put(&file, drop, "result", "1"));
        let menu = values(&file, drop);
        assert_eq!(menu["items"], "OPTION_A_010, OPTION_B_010");
        assert_eq!(menu["result"], "1");
        assert!(doc_xml(&file).contains(">OPTION_B_010<"));
        assert!(file.set(drop, props! { Key::wire("result") => 2 }).is_err());
        let file = reopened(&file.remove(drop).unwrap());
        let xml = doc_xml(&file);
        assert!(xml.contains("DROPDOWN_FIELD_010"));
        assert!(!xml.contains("FixtureDropdown010") && !xml.contains("OPTION_B_010"));
    }
}

#[test]
fn add_and_remove_form_fields_preserves_neighboring_text() {
    use crate::NewNode;
    for eager in [false, true] {
        let file = open("<w:p><w:r><w:t>Before</w:t></w:r></w:p>", eager);
        let added = file
            .add(
                "/body/p[1]",
                NewNode::wire("formfield")
                    .prop(Key::wire("name"), "Email")
                    .prop(Key::wire("value"), "A&B"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/formfield[1]");
        let file = reopened(&added.file);
        assert_eq!(values(&file, "/formfield[Email]")["text"], "A&B");
        let menu = file
            .add(
                "/body",
                NewNode::wire("formfield")
                    .prop(Key::wire("type"), "dropdown")
                    .prop(Key::wire("items"), "A&B,C")
                    .prop(Key::wire("result"), 1),
            )
            .unwrap();
        let file = reopened(&put(&menu.file, "/formfield[2]", "text", "a&b"));
        assert_eq!(values(&file, "/formfield[2]")["result"], "0");
        let file = reopened(
            &file
                .set(
                    "/formfield[Email]",
                    props! {Key::wire("type") => "check", Key::wire("checked") => true},
                )
                .unwrap(),
        );
        assert_eq!(file.query("formfield[checked=true]").unwrap().count(), 1);
        assert!(doc_xml(&file).contains("FORMCHECKBOX"));
        assert_eq!(values(&file, "/formfield[Email]")["text"], "");
        let file = reopened(&file.remove("/formfield[Email]").unwrap());
        let xml = doc_xml(&file);
        assert!(xml.contains("Before") && !xml.contains("Email") && !xml.contains("FORMCHECKBOX"));
    }
}

#[test]
fn form_fields_respect_split_runs_and_ignore_ordinary_fields() {
    let body = r#"<w:p><w:fldSimple w:instr="PAGE"/>
      <w:r><w:fldChar w:fldCharType="begin"><w:ffData>
        <w:enabled w:val="off"/><w:textInput/>
      </w:ffData></w:fldChar></w:r>
      <w:r><w:instrText> FORM</w:instrText></w:r><w:r><w:instrText>TEXT </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let path = "/formfield[1]";
    let file = open(body, false);
    let read = values(&file, path);
    assert_eq!(read["text"], "ab");
    assert_eq!(read["enabled"], "false");
    let file = reopened(&put(&file, path, "text", "\nwith\ttabs\n"));
    assert_eq!(values(&file, path)["text"], "\nwith\ttabs\n");
    assert!(file.set(path, props! {Key::wire("checked")=>true}).is_err());
    assert!(doc_xml(&file.remove(path).unwrap()).contains("PAGE"));
    let shared = body.replace(
        "w:fldCharType=\"end\"/>",
        "w:fldCharType=\"end\"/><w:t>keep</w:t>",
    );
    assert!(open(&shared, false).remove(path).is_err());
}

#[test]
fn form_input_refusals_name_the_target_and_limit() {
    let file = super::open("microsoft-office/word/word-legacy-form-unprotected.docx");
    let error = file
        .set(
            "/formfield[1]",
            props! {Key::wire("text") => "x".repeat(25)},
        )
        .unwrap_err();
    assert_eq!(error.code(), crate::Code::InvalidValue);
    assert!(error.message().contains("maxLength of 24"));
    let error = file
        .set(
            "/formfield[3]",
            props! {Key::wire("name")=>"FixtureText010"},
        )
        .unwrap_err();
    assert_eq!(error.code(), crate::Code::DuplicateName);
    assert!(error.message().contains("/formfield[3]"));
    let error = file
        .add(
            "/body",
            crate::NewNode::wire("formfield").prop(Key::wire("name"), "FixtureCheck010"),
        )
        .unwrap_err();
    assert_eq!(error.code(), crate::Code::DuplicateName);
    assert!(error.message().contains("new form field"));
}

#[test]
fn dropdown_arrays_keep_commas_and_distinguish_numeric_names_from_indices() {
    let file = open("<w:p/>", false);
    let menu = crate::NewNode::wire("formfield").prop(Key::wire("type"), "dropdown");
    let file = file
        .add(
            "/body",
            menu.prop(Key::wire("items"), vec!["x,y", "2", "z"]),
        )
        .unwrap()
        .file;
    let path = "/formfield[1]";
    let file = reopened(&put(&file, path, "text", "2"));
    let node = file.get(path).unwrap();
    let value = node
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "items")
        .unwrap();
    assert!(
        matches!(value.value(),crate::node::Value::List(items) if items.as_ref()==["x,y","2","z"])
    );
    assert_eq!(values(&file, path)["result"], "1");
    assert_eq!(values(&put(&file, path, "result", "2"), path)["text"], "z");
    for bad in ["", "P,,Q"] {
        let error = file
            .set(path, props! {Key::wire("items")=>bad})
            .unwrap_err();
        assert_eq!(error.code(), crate::Code::InvalidValue);
    }
}

#[test]
fn section_break_keeps_the_layout_of_the_content_it_closes() {
    let body = r#"<w:p/><w:sectPr w:rsidR="005B5A11" w:rsidSect="005B5A11"><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="567" w:right="568" w:bottom="569" w:left="570" w:header="110" w:footer="111" w:gutter="72"/><w:cols w:num="2" w:space="708"/><w:titlePg/><w:docGrid w:linePitch="360"/><w:sectPrChange w:id="1" w:author="Ada"><w:sectPr><w:type w:val="oddPage"/></w:sectPr></w:sectPrChange></w:sectPr>"#;
    for eager in [false, true] {
        let original = open(body, eager);
        let layout = values(&original, "/section[1]");
        let add = |node| reopened(&original.add("/body", node).unwrap());
        let section = || crate::NewNode::wire("section");
        let bare = add(section());
        assert_eq!(values(&bare, "/section[1]"), layout);
        assert_eq!(values(&bare, "/section[2]"), layout);
        let xml = doc_xml(&bare);
        assert_eq!(xml.matches("<w:sectPrChange").count(), 1);
        assert_eq!(xml.matches("w:rsid").count(), 2);
        assert_eq!(xml.matches("xmlns:w=").count(), 1);

        let land = add(section().prop(Key::wire("orientation"), "landscape"));
        let first = values(&land, "/section[1]");
        assert_eq!(first["pageWidth"], layout["pageHeight"]);
        assert_eq!(first["pageHeight"], layout["pageWidth"]);
        assert_eq!(values(&land, "/section[2]"), layout);

        let top = add(section().prop(Key::wire("marginTop"), "1in"));
        let mut wanted = layout.clone();
        wanted.insert("marginTop".into(), "2.54cm".into());
        assert_eq!(values(&top, "/section[1]"), wanted);
        assert_eq!(values(&top, "/section[2]"), layout);
    }
}

#[test]
fn section_break_completes_partial_margins_only_on_the_copy() {
    let source = open(
        r#"<w:p/><w:sectPr><w:pgMar w:top="1440" w:right="567" w:bottom="568" w:left="569"/></w:sectPr>"#,
        false,
    );
    let original = values(&source, "/section[1]");
    for node in [
        crate::NewNode::wire("section"),
        crate::NewNode::wire("section").prop(Key::wire("marginTop"), "1in"),
    ] {
        let file = reopened(&source.add("/body", node).unwrap());
        let copy = values(&file, "/section[1]");
        for (key, value) in &original {
            assert_eq!(&copy[key], value);
        }
        assert_eq!(copy["marginHeader"], "1.27cm");
        assert_eq!(copy["marginFooter"], "1.27cm");
        assert_eq!(copy["marginGutter"], "0cm");
        assert_eq!(values(&file, "/section[2]"), original);
    }
}

#[test]
fn section_break_keeps_the_last_header_and_page_size() {
    let source = super::open("ooxml/docx/Headers.docx");
    let mut expected = values(&source, "/section[3]");
    assert_eq!(expected["headerRef"], "/word/header3.xml");
    assert_eq!(expected["pageWidth"], "595.3pt");
    let result = reopened(&source.add("/", crate::NewNode::wire("section")).unwrap());
    assert_eq!(values(&result, "/section[4]"), expected);
    expected.insert("type".into(), "nextPage".into());
    assert_eq!(values(&result, "/section[3]"), expected);
}

#[test]
fn section_break_reuses_the_body_namespace_and_binds_new_containers_once() {
    for body in ["<w:p/>", "<w:p/><w:sectPr/>"] {
        let source = open(body, false);
        let result = source
            .add(
                "/body",
                crate::NewNode::wire("section")
                    .prop(Key::wire("pgBorders"), "box")
                    .prop(Key::wire("footnotePr.pos"), "pageBottom"),
            )
            .unwrap();
        assert_eq!(doc_xml(&result).matches("xmlns:w=").count(), 1);
        assert_eq!(
            values(&reopened(&result), "/section[1]")["pgBorders.top"],
            "single"
        );
    }
    let xml = format!(
        r#"<document xmlns="{W}" xmlns:w="urn:other"><body><p/><sectPr><w:titlePg/></sectPr></body></document>"#
    );
    let source = crate::open_bytes(package(&xml, None)).unwrap();
    let result = source
        .add(
            "/body",
            crate::NewNode::wire("section").prop(Key::wire("pgBorders"), "box"),
        )
        .unwrap();
    let xml = doc_xml(&result);
    assert_eq!(xml.matches(&format!(r#"xmlns:w="{W}""#)).count(), 1);
    let layout = values(&reopened(&result), "/section[1]");
    assert_eq!(layout["pgBorders.top"], "single");
    assert!(!layout.contains_key("titlePage"));
}

#[test]
fn section_break_add_and_set_share_local_layout() {
    let props = [
        ("titlePage", "true"),
        ("noEndnote", "true"),
        ("direction", "rtl"),
        ("rtlGutter", "true"),
        ("formProt", "true"),
        ("textDirection", "tbRl"),
        ("docGrid.linePitch", "360"),
        ("docGrid.type", "lines"),
        ("docGrid.charSpace", "-100"),
        ("lineNumbers", "restartSection"),
        ("lineNumberDistance", "288"),
        ("lineNumberCountBy", "5"),
        ("paperSrc.other", "4"),
        ("paperSrc.first", "1"),
        ("pageNumFmt", "lowerRoman"),
        ("pageStart", "8"),
        ("pageNumChapterStyle", "2"),
        ("pageNumChapterSeparator", "period"),
        ("vAlign", "center"),
        ("type", "continuous"),
        ("orientation", "landscape"),
        ("columns", "2"),
        ("columns.separator", "true"),
        ("columns.equalWidth", "true"),
        ("endnotePr.numRestart", "eachSect"),
        ("endnotePr.numFmt", "upperLetter"),
        ("endnotePr.numStart", "2"),
        ("endnotePr.pos", "docEnd"),
        ("footnotePr.numRestart", "eachPage"),
        ("footnotePr.numStart", "1"),
        ("footnotePr.numFmt", "chicago"),
        ("footnotePr.pos", "beneath"),
        ("pgBorders.offsetFrom", "page"),
        ("pgBorders.zOrder", "back"),
        ("pgBorders.display", "firstPage"),
    ];
    for eager in [false, true] {
        let f = open(
            r#"<w:p/><w:sectPr><w:pgNumType w:start="3"/></w:sectPr>"#,
            eager,
        );
        let mut node = crate::NewNode::wire("section")
            .prop(Key::wire("pgBorders"), "box")
            .prop(Key::wire("pgBorders.left"), "double;1pt;aa8800;10");
        for (key, val) in props {
            node = node.prop(Key::wire(key), val);
        }
        let f = reopened(&f.add("/", node).unwrap());
        let section = "/section[1]";
        let layout = values(&f, section);
        for (key, val) in props {
            assert_eq!(layout[key], val, "{key}");
        }
        assert_eq!(layout["pgBorders.top.sz"], "32");
        assert_eq!(layout["pgBorders.left"], "double");
        assert_eq!(layout["pgBorders.left.sz"], "8");
        assert_eq!(layout["pgBorders.left.color"], "AA8800");
        assert_eq!(layout["pgBorders.left.space"], "10");
        assert_eq!(values(&f, "/section[2]")["pageStart"], "3");
        let xml = doc_xml(&f);
        assert!(xml.contains(r#"w:restart="newSection""#));
        assert!(xml.contains(r#"w:val="beneathText""#));
        let f = reopened(
            &f.set(
                section,
                props! {
                    Key::wire("pageStart")=>"off", Key::wire("pgBorders")=>"none",
                    Key::wire("lineNumbers")=>"restartPage", Key::wire("direction")=>"ltr",
                    Key::wire("vAlign")=>"none"
                },
            )
            .unwrap(),
        );
        let layout = values(&f, section);
        assert_eq!(layout["pageNumFmt"], "lowerRoman");
        assert_eq!(layout["lineNumbers"], "restartPage");
        assert_eq!(layout["direction"], "ltr");
        assert!(!layout.contains_key("pageStart") && !layout.contains_key("vAlign"));
        assert!(!doc_xml(&f).contains("pgBorders"));
        let f = f
            .add("/body", crate::NewNode::wire("sectionbreak"))
            .unwrap();
        assert_eq!(values(&f, "/section[2]")["type"], "nextPage");
        assert_eq!(values(&f, "/section[3]")["pageStart"], "3");
    }
}

#[test]
fn section_attributes_preserve_other_namespaces_and_reject_invalid_values() {
    let f = open(
        r#"<w:p/><w:sectPr xmlns:q="urn:other"><q:titlePg/><w:footnotePr><q:numFmt/><w:numStart w:val="4"/></w:footnotePr><w:pgNumType q:start="old" w:fmt="decimal"/><w:cols w:equalWidth="0" w:num="2"><w:col w:w="3000" w:space="200"/><w:col w:w="3000" w:space="0"/></w:cols></w:sectPr>"#,
        false,
    );
    let section = "/body/section[1]";
    let layout = values(&f, section);
    assert!(!layout.contains_key("titlePage"));
    assert_eq!(layout["colSpaces"], "200,0");
    let f = reopened(
        &f.set(
            section,
            props! {
                Key::wire("pageStart")=>7, Key::wire("footnotePr.numFmt")=>"lowerLetter",
                Key::wire("marginTop")=>"1in", Key::wire("lineNumberDistance")=>300
            },
        )
        .unwrap(),
    );
    let xml = doc_xml(&f);
    assert!(xml.contains(r#"q:start="old""#) && xml.contains("<q:numFmt/>"));
    assert!(xml.find("w:numFmt").unwrap() < xml.find("w:numStart").unwrap());
    let layout = values(&f, section);
    assert_eq!(layout["pageStart"], "7");
    assert_eq!(layout["footnotePr.numStart"], "4");
    assert!(!layout.contains_key("lineNumbers"));
    for (k, v) in [
        ("paperSrc.first", "65536"),
        ("lineNumberCountBy", "0"),
        ("pageStart", "-1"),
        ("headerRef", "foo"),
        ("pgBorders.bottom", "single;999"),
        ("endnotePr.pos", "pageBottom"),
    ] {
        assert!(f.set(section, props! {Key::wire(k)=>v}).is_err(), "{k}");
    }
}

#[test]
fn section_number_formats_and_boolean_direction_round_trip() {
    let source = open(
        r#"<w:p/><w:sectPr><w:pgNumType w:fmt="decimalFullWidth"/></w:sectPr>"#,
        false,
    );
    let path = "/section[1]";
    assert_eq!(values(&source, path)["pageNumFmt"], "decimalFullWidth");
    let changed = reopened(
        &source
            .set(
                path,
                props! {
                    Key::wire("pageNumFmt") => "decimalZero",
                    Key::wire("footnotePr.numFmt") => "ideographZodiacTraditional",
                    Key::wire("endnotePr.numFmt") => "decimalFullWidth",
                    Key::wire("bidi") => true,
                },
            )
            .unwrap(),
    );
    let layout = values(&changed, path);
    assert_eq!(layout["pageNumFmt"], "decimalZero");
    assert_eq!(layout["footnotePr.numFmt"], "ideographZodiacTraditional");
    assert_eq!(layout["endnotePr.numFmt"], "decimalFullWidth");
    assert_eq!(layout["direction"], "rtl");
    for (input, expected) in [
        ("true", "rtl"),
        ("false", "ltr"),
        ("on", "rtl"),
        ("off", "ltr"),
        ("rtl", "rtl"),
    ] {
        assert_eq!(
            values(&put(&source, path, "bidi", input), path)["direction"],
            expected
        );
    }
    assert!(
        source
            .set(path, props! {Key::wire("direction")=>"on"})
            .is_err()
    );
}

#[test]
fn section_aliases_and_strict_text_flow() {
    let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    let xml = format!(
        r#"<s:document xmlns:s="{strict}"><s:body><s:p/><s:sectPr><s:titlePg/><s:bidi s:val="off"/></s:sectPr></s:body></s:document>"#
    );
    let f = crate::open_bytes(package(&xml, None)).unwrap();
    let file = put(&f, "/section[1]", "textDirection", "tbRl");
    assert!(doc_xml(&file).contains(r#"w:val="rl""#));
    let f = reopened(
        &file
            .add(
                "/body",
                crate::NewNode::wire("section")
                    .prop(Key::wire("break"), "even")
                    .prop(Key::wire("columns"), "2,1in"),
            )
            .unwrap(),
    );
    let layout = values(&f, "/section[1]");
    assert_eq!(layout["type"], "evenPage");
    assert_eq!(layout["columns"], "2");
    assert_eq!(layout["columnSpace"], "2.54cm");
    let layout = values(&f, "/section[2]");
    assert_eq!(layout["textDirection"], "tbRl");
    assert_eq!(layout["titlePage"], "true");
    assert_eq!(layout["direction"], "ltr");
}

#[test]
fn recalculating_sequences_matches_refresh_after_resets() {
    for (reset, first, second) in [
        ("abc", "?", "?"),
        ("5000000000", "5000000000", "5000000001"),
    ] {
        let body = format!(
            r#"<w:p><w:fldSimple w:instr=" SEQ Fig \r {reset} "><w:r><w:t>?</w:t></w:r></w:fldSimple><w:fldSimple w:instr=" SEQ Fig "><w:r><w:t>?</w:t></w:r></w:fldSimple></w:p>"#
        );
        for eager in [false, true] {
            let file = open(&body, eager);
            let refreshed = file.refresh(&crate::refresh::Options::new()).unwrap();
            let actual = put(&file, "/", "recalcFields", "seq");
            assert_eq!(doc_xml(&actual), doc_xml(refreshed.file()), "reset {reset}");
            assert_eq!(actual.text().unwrap().trim(), format!("{first}{second}"));
        }
    }
}

#[test]
fn document_compatibility_modes_are_checked_on_write() {
    let file = open("<w:p/>", false);
    for mode in ["11", "12", "14", "15"] {
        let result = put(&file, "/", "compatibility.mode", mode);
        assert_eq!(values(&reopened(&result), "/")["compatibility.mode"], mode);
    }
    for mode in ["-1", "0", "13", "99", "modern"] {
        let err = file
            .set("/", props! { Key::wire("compatibility.mode") => mode })
            .unwrap_err();
        assert_eq!(err.code(), crate::Code::InvalidValue);
        assert!(err.to_string().contains("11, 12, 14 or 15"));
    }
}

#[test]
fn document_settings_are_ordered_and_round_trip() {
    fn part(file: &File, name: &str) -> String {
        use std::io::Read as _;
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
        let mut xml = String::new();
        zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap();
        xml
    }
    let body = r#"<w:p><w:fldSimple w:instr=" SEQ Figure \r 4 \* ROMAN "><w:r><w:t>?</w:t></w:r></w:fldSimple><w:fldSimple w:instr=" TITLE "><w:r><w:t>untouched</w:t></w:r></w:fldSimple></w:p>"#;
    for eager in [false, true] {
        let original = open(body, eager);
        let edited = original
            .set(
                "/",
                props::Props::from_wire([
                    ("compatibility.mode", "15"),
                    ("updateFieldsOnOpen", "true"),
                    ("defaultTabStop", "0.5in"),
                    ("evenAndOddHeaders", "true"),
                    ("autoHyphenation", "true"),
                    ("embedFonts", "true"),
                    ("charSpacingControl", "punctuation"),
                    ("autoSpaceDN", "false"),
                    ("kinsoku", "true"),
                    ("overflowPunct", "false"),
                    ("autoSpaceDE", "true"),
                    ("recalcFields", "seq"),
                    ("title", "Draft"),
                ]),
            )
            .unwrap();
        let file = reopened(&edited);
        let view = values(&file, "/");
        for (key, value) in [
            ("compatibility.mode", "15"),
            ("charSpacingControl", "compressPunctuation"),
            ("autoHyphenation", "true"),
            ("evenAndOddHeaders", "true"),
            ("updateFields", "true"),
            ("title", "Draft"),
            ("protection", "none"),
            ("protectionEnforced", "false"),
        ] {
            assert_eq!(view[key], value, "{key}");
        }
        assert!(!view.contains_key("autoSpaceDE") && !view.contains_key("embedFonts"));
        assert!(part(&file,"word/settings.xml").contains(r#"<w:embedTrueTypeFonts/><w:defaultTabStop w:val="720"/><w:autoHyphenation/><w:evenAndOddHeaders/><w:characterSpacingControl w:val="compressPunctuation"/><w:updateFields/><w:compat><w:compatSetting w:name="compatibilityMode""#));
        assert!(part(&file,"word/styles.xml").contains(r#"<w:docDefaults><w:pPrDefault><w:pPr><w:kinsoku/><w:overflowPunct w:val="0"/><w:autoSpaceDE/><w:autoSpaceDN w:val="0"/>"#));
        let xml = doc_xml(&file);
        assert!(
            xml.contains(">IV</w:t>") && xml.contains(">untouched</w:t>"),
            "{xml}"
        );
        assert!(part(&file, "[Content_Types].xml").contains("wordprocessingml.settings+xml"));
        assert!(part(&file, "word/_rels/document.xml.rels").contains("relationships/settings"));
        let tracking = put(&file, "/", "trackChanges", "true");
        assert_eq!(values(&tracking, "/")["trackRevisions"], "true");
        assert!(
            tracking
                .set(
                    "/",
                    props! {
                        Key::wire("trackRevisions") => false,
                        Key::wire("updateFields") => false,
                    }
                )
                .is_err()
        );
        let off = put(&tracking, "/", "trackRevisions", "false");
        assert!(!values(&reopened(&off), "/").contains_key("trackRevisions"));
        for (key, value) in [
            ("defaultTabStop", "32768"),
            ("recalcFields", "toc"),
            ("protection", "none"),
            ("bookFoldReversePrinting", "true"),
        ] {
            assert!(
                original.set("/", props! {Key::wire(key) => value}).is_err(),
                "{key}"
            );
        }
        assert!(
            original
                .set("/metadata", props! {Key::wire("mirrorMargins") => true})
                .is_err()
        );
    }
}

#[test]
fn floating_picture_placement_and_crop_round_trip() {
    const PATH: &str = "/body/p[1]/picture[1]";
    let png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let picture = || crate::NewNode::wire("picture").prop(Key::wire("src"), png);
    for eager in [false, true] {
        let file = open("<w:p/><w:sectPr/>", eager);
        assert!(
            file.add("/body/p[1]", picture().prop(Key::wire("wrap"), "square"))
                .is_err()
        );
        let picture = picture()
            .prop(Key::wire("anchor"), true)
            .prop(Key::wire("hRelative"), "margin")
            .prop(Key::wire("hAlign"), "right")
            .prop(Key::wire("hPosition"), "2cm")
            .prop(Key::wire("vAlign"), "top")
            .prop(Key::wire("relativeHeight"), u32::MAX)
            .prop(Key::wire("wrap"), "tight")
            .prop(Key::wire("behindText"), false)
            .prop(Key::wire("crop"), "1.234,2,3,4");
        let file = file.add("/body/p[1]", picture).unwrap().into_file();
        let initial = values(&reopened(&file), PATH);
        assert_eq!(initial["anchor"], "true");
        assert_eq!(initial["relativeHeight"], "4294967295");
        assert_eq!(initial["hAlign"], "right");
        assert!(!initial.contains_key("hPosition"));
        assert_eq!(initial["hRelative"], "margin");
        assert_eq!(initial["vAlign"], "top");
        assert_eq!(initial["wrap"], "tight");
        assert_eq!(initial["crop"], "1.234,2,3,4");
        let edited = file
            .set(
                PATH,
                props! {
                    Key::wire("cropLeft") => "10.5%",
                    Key::wire("cropBottom") => 20,
                    Key::wire("hPosition") => "-5pt",
                    Key::wire("vPosition") => "10pt",
                    Key::wire("vRelative") => "page",
                    Key::wire("behindText") => true,
                    Key::wire("wrap") => "none",
                },
            )
            .unwrap();
        let result = values(&reopened(&edited), PATH);
        assert_eq!(result["crop"], "10.5,2,3,20");
        assert_eq!(result["hPosition"], "-5pt");
        assert_eq!(result["vPosition"], "10pt");
        assert_eq!(result["vRelative"], "page");
        assert_eq!(result["behindText"], "true");
        assert_eq!(result["wrap"], "none");
        assert!(!result.contains_key("vAlign"));
        assert_eq!(result["relId"], initial["relId"]);
        assert_eq!(
            put(&edited, PATH, "crop", "10.5,2,3,20")
                .to_bytes()
                .unwrap(),
            edited.to_bytes().unwrap()
        );
        for (key, bad) in [
            ("crop", "1,2"),
            ("cropLeft", "-0.1"),
            ("cropRight", "100.1"),
            ("cropTop", "NaN"),
            ("wrap", "bad"),
            ("hRelative", "paragraph"),
            ("vPosition", "2147483648"),
        ] {
            assert!(
                edited.set(PATH, props! {Key::wire(key) => bad}).is_err(),
                "{key}"
            );
        }
    }
}

#[test]
fn crop_splices_preserve_the_blip_and_other_drawings() {
    let inline = PICTURE.replace("wp:anchor", "wp:inline").replace(
        r#"<a:blip r:embed="image"/><a:srcRect l="12500" t="6000" r="18000" b="9000"/>"#,
        r#"<a:blip r:embed="image"><a:extLst/></a:blip><a:stretch/>"#,
    );
    let file = open(&format!("<w:p>{PICTURE}{inline}</w:p><w:sectPr/>"), true);
    let path = "/body/p[1]/picture[2]";
    let before = doc_xml(&file);
    assert!(
        file.set(path, props! { Key::wire("behindText") => true })
            .is_err()
    );
    let file = put(&file, path, "crop", "5");
    let after = doc_xml(&file);
    assert!(after.contains("</a:blip><a:srcRect"));
    assert_eq!(values(&reopened(&file), path)["crop"], "5,5,5,5");
    let start = after.rfind("<a:srcRect").unwrap();
    let end = start + after[start..].find("/>").unwrap() + 2;
    assert_eq!(after[..start].to_owned() + &after[end..], before);
    let edited = put(&file, "/body/p[1]/picture[1]", "cropRight", "7");
    assert_eq!(
        doc_xml(&edited),
        after.replacen(r#"r="18000""#, r#"r="7000""#, 1)
    );
}

#[test]
fn drawing_shape_and_textbox_edits_preserve_other_runs_and_undo() {
    for eager in [false, true] {
        let file = document(eager);
        let original = file.to_bytes().unwrap();
        let commit = file
            .edit(|tx| {
                let shape = tx.add(
                    "/body/p[1]",
                    crate::NewNode::wire("shape")
                        .prop(Key::wire("geometry"), "ellipse")
                        .prop(Key::wire("fill"), "red")
                        .prop(Key::wire("line"), "dash;1pt;004488")
                        .prop(Key::wire("alt"), "A & B"),
                )?;
                assert_eq!(shape.to_string(), "/body/p[1]/shape[2]");
                tx.set(
                    &shape,
                    props! {
                        Key::wire("width") => "2in",
                        Key::wire("fill.opacity") => "45%",
                        Key::wire("line.width") => "2pt",
                        Key::wire("rotation") => 45,
                        Key::wire("hAlign") => "center",
                        Key::wire("wrap") => "tight",
                    },
                )?;
                let path = tx.add(
                    "/body",
                    crate::NewNode::wire("textbox")
                        .prop(Key::wire("text"), "Hi <A>")
                        .prop(Key::wire("fill.gradient"), "FF6B6B,FFE66D")
                        .prop(Key::wire("fill.opacity"), "75")
                        .prop(Key::wire("vRelative"), "page")
                        .prop(Key::wire("vAlign"), "bottom")
                        .prop(Key::wire("shadow"), true)
                        .prop(Key::wire("autoFit"), true),
                )?;
                assert_eq!(path.to_string(), "/body/textbox[1]");
                tx.set(
                    &path,
                    props! {
                        Key::wire("anchor.y") => "-1pt",
                        Key::wire("textDirection") => "eaVert",
                        Key::wire("textAnchor") => "center",
                        Key::wire("inset.top") => "2pt",
                        Key::wire("autoFit") => false,
                    },
                )?;
                Ok(())
            })
            .unwrap();
        let result = reopened(commit.file());
        let shape = values(&result, "/body/p[1]/shape[2]");
        assert!(doc_xml(&result).contains(r#"descr="A &amp; B""#));
        assert_eq!(shape["name"], "Shape");
        assert_eq!(shape["alt"], "A & B");
        assert_eq!(shape["hAlign"], "center");
        assert_eq!(shape["geometry"], "ellipse");
        assert_eq!(
            result
                .get("/body/textbox[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Hi <A>")
        );
        let xml = doc_xml(&result);
        for part in [
            DRAWING,
            PICTURE,
            OLE,
            REV,
            r#"id="5""#,
            r#"id="6""#,
            r#"rot="2700000""#,
            r#"w="25400""#,
            r#"val="004488""#,
            r#"val="dash""#,
            r#"val="45000""#,
            r#"val="75000""#,
            r#"tIns="25400""#,
            r#"anchor="ctr""#,
            r#"vert="eaVert""#,
            "<a:noAutofit",
            "<a:outerShdw",
            "-12700</wp:posOffset>",
        ] {
            assert!(xml.contains(part), "{part} in {xml}");
        }
        assert_eq!(xml.matches("cx=\"1828800\"").count(), 2);
        assert!(!xml.contains("spAutoFit"));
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

#[test]
fn drawing_shape_rejects_ambiguous_targets_and_invalid_changes() {
    let alternate = format!(
        r#"<w:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{DRAWING}</mc:Choice><mc:Fallback><w:r><w:pict/></w:r></mc:Fallback></mc:AlternateContent></w:p>"#
    );
    for body in [alternate, format!("<w:p>{DRAWING}{DRAWING}</w:p>")] {
        let file = open(&body, false);
        let old = file.to_bytes().unwrap();
        assert!(
            file.set("/body/p[1]/shape[1]", props! {Key::wire("fill")=>"red"})
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), old);
    }
    let file = document(false);
    for (key, v) in [
        ("geometry", "bogus"),
        ("width", "0"),
        ("line", "solid;2pt;badcolor"),
        ("line.style", "invalid"),
        ("fill.opacity", "101"),
        ("wrap", "bogus"),
        ("hRelative", "line"),
    ] {
        assert!(
            file.set("/body/p[1]/shape[1]", props! {Key::wire(key)=>v})
                .is_err(),
            "{key}"
        );
    }
}

#[test]
fn drawing_shape_strict_story_and_percentages() {
    let xml = r#"<s:document xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main"><s:body><s:sectPr/></s:body></s:document>"#;
    let file = crate::open_bytes(package(xml, None)).unwrap();
    let added = file
        .add(
            "/body",
            crate::NewNode::wire("textbox")
                .prop(Key::wire("text"), "Strict")
                .prop(Key::wire("fill.gradient"), "FF0000,0000FF")
                .prop(Key::wire("fill.opacity"), 50)
                .prop(Key::wire("shadow"), true),
        )
        .unwrap();
    let result = reopened(&put(&added, "/body/textbox[1]", "line.style", "dot"));
    let xml = doc_xml(&result);
    for expected in [
        r#"pos="100%""#,
        r#"val="50%""#,
        r#"val="35%""#,
        r#"val="dot""#,
        "<w:txbxContent>",
    ] {
        assert!(xml.contains(expected), "{expected} in {xml}");
    }
    assert!(!xml.contains("drawingml/2006/"));
    assert_eq!(
        result
            .get("/body/textbox[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("Strict")
    );
}

#[test]
fn drawing_shape_inline_textbox_keeps_extensions_and_schema_order() {
    let ext = r#"<a:extLst><a:ext uri="sample"><x:keep xmlns:x="urn:test" x:data='1'/></a:ext></a:extLst>"#;
    let drawing = format!(
        r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1" cy="2"/><wp:docPr id="9" name="Sample"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/><a:ln><a:round/>{ext}</a:ln>{ext}</wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx><wps:bodyPr><a:normAutofit/>{ext}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    );
    let file = open(&drawing, false);
    let path = "/body/textbox[1]";
    assert!(
        file.set(path, props! {Key::wire("wrap")=>"square"})
            .is_err()
    );
    let result = file
        .set(
            path,
            props! {
                Key::wire("fill") => "none",
                Key::wire("line.color") => "123456",
                Key::wire("line.style") => "dot",
                Key::wire("autoFit") => true
            },
        )
        .unwrap();
    let xml = doc_xml(&reopened(&result));
    assert_eq!(xml.matches(ext).count(), 3);
    assert!(!xml.contains("normAutofit"));
    let positions = [
        "<a:noFill",
        "<a:ln",
        "<a:solidFill",
        "<a:prstDash",
        "<a:round",
        "<a:extLst",
        "<wps:bodyPr",
        "<a:spAutoFit",
    ]
    .map(|tag| xml.find(tag).unwrap());
    assert!(positions.is_sorted());
}

#[test]
fn drawing_shape_conflicts_are_symmetric_on_set_and_add() {
    let base = document(false);
    let file = base
        .add("/body", crate::NewNode::wire("textbox"))
        .unwrap()
        .into_file();
    let original = file.to_bytes().unwrap();
    for (kind, path) in [
        ("shape", "/body/p[1]/shape[1]"),
        ("textbox", "/body/textbox[1]"),
    ] {
        for (lhs, rhs) in [
            (("hAlign", "center"), ("anchor.x", "1pt")),
            (("vAlign", "top"), ("anchor.y", "2pt")),
            (("fill", "none"), ("fill.gradient", "red-blue")),
            (("wrap", "behind"), ("wrap", "square")),
        ] {
            for ((a, x), (b, y)) in [(lhs, rhs), (rhs, lhs)] {
                let node = crate::NewNode::wire(kind)
                    .prop(Key::wire(a), x)
                    .prop(Key::wire(b), y);
                let add = file.add("/body", node).unwrap_err();
                let set = file
                    .set(path, props! {Key::wire(a)=>x,Key::wire(b)=>y})
                    .unwrap_err();
                for e in [add, set] {
                    assert_eq!(e.code(), crate::Code::InvalidValue, "{a}, {b}: {e}");
                    assert_eq!(e.property_wire(), Some(b));
                }
            }
        }
    }
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn drawing_shape_noops_and_preset_adjustments() {
    let story = r#"<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx><wps:bodyPr anchor='ctr'><a:noAutofit/></wps:bodyPr>"#;
    let paint = r#"<a:solidFill><a:srgbClr val='FF0000'><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:ln w='12700'><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:prstDash val="solid"/></a:ln>"#;
    let guides = r#"<a:gd name="adj1" fmla="val -20833"/><a:gd name="adj2" fmla="val 62500"/>"#;
    let drawing = DRAWING
        .replace("<wps:bodyPr/>", story)
        .replace("-63500</wp:posOffset>", "100</wp:posOffset>")
        .replace("prst=\"rect\"", "prst='wedgeRectCallout'")
        .replace("<a:avLst/>", &format!("<a:avLst>{guides}</a:avLst>"))
        .replace("</wps:spPr>", &format!("{paint}</wps:spPr>"))
        .replace("behindDoc=\"1\"", "behindDoc='false'")
        .replace(r#"<wp:wrapSquare wrapText="bothSides"/>"#, "<wp:wrapNone/>")
        .replace(
            "name=\"Box\"",
            r#"name='Box' descr='A &amp; &quot;B&quot;'"#,
        );
    for eager in [false, true] {
        let file = open(&format!("<w:p>{drawing}</w:p>"), eager);
        let path = "/body/textbox[1]";
        let shape_path = "/body/p[1]/shape[1]";
        let fields = values(&file, shape_path);
        let offset = put(&file, shape_path, "anchor.x", &fields["anchor.x"]);
        assert_eq!(offset.to_bytes().unwrap(), file.to_bytes().unwrap());
        let alt = &fields["alt"];
        assert_eq!(alt, "A & \"B\"");
        let geom = &values(&file, path)["geometry"];
        assert_eq!(geom, "WedgeRectCallout");
        let same = file
            .set(
                path,
                props! {
                    Key::wire("geometry") => geom.as_str(),
                    Key::wire("alt") => alt.as_str(),
                    Key::wire("height") => "0.5in",
                    Key::wire("fill") => "FF0000",
                    Key::wire("fill.opacity") => "50%",
                    Key::wire("line.color") => "00FF00",
                    Key::wire("line.width") => "1pt",
                    Key::wire("line.style") => "solid",
                    Key::wire("autoFit") => false,
                    Key::wire("textAnchor") => "center",
                    Key::wire("wrap") => "front",
                    Key::wire("vAlign") => "bottom",
                },
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        let same = put(&file, path, "fill", "FF0000");
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        let same = put(&file, path, "fill.opacity", "50");
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        let changed = put(&file, path, "geometry", "rightArrow");
        let xml = doc_xml(&changed);
        assert!(!xml.contains("adj1") && !xml.contains("adj2"));
        assert!(xml.contains("<a:avLst") && xml.contains(paint) && xml.contains(story));
        assert_eq!(values(&reopened(&changed), path)["geometry"], "RightArrow");
    }
}

#[test]
fn drawing_shape_absolute_size_overrides_only_the_resized_axis() {
    let relative = r#"<wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH><wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>10000</wp14:pctHeight></wp14:sizeRelV>"#;
    let drawing = DRAWING.replace("</wp:anchor>", &format!("{relative}</wp:anchor>"));
    let body = format!(
        r#"<w:p xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing">{drawing}</w:p>"#
    );
    let path = "/body/p[1]/shape[1]";
    let file = open(&body, false);
    let width = put(&file, path, "width", "1in");
    let xml = doc_xml(&width);
    assert!(!xml.contains("sizeRelH") && xml.contains("sizeRelV"));
    let height = put(&width, path, "height", "3in");
    assert!(!doc_xml(&height).contains("sizeRelV"));
    let zero = open(&body.replace(">50000<", ">0<"), false);
    assert!(doc_xml(&put(&zero, path, "width", "2in")).contains("sizeRelH"));
}

#[test]
fn drawing_shape_refusals_name_the_wrapper_and_target() {
    for (start, end, reason) in [
        ("<w:hyperlink>", "</w:hyperlink>", "hyperlink"),
        (
            r#"<w:ins w:id="1" w:author="A">"#,
            "</w:ins>",
            "tracked change",
        ),
    ] {
        let file = open(&format!("<w:p/><w:p>{start}{DRAWING}{end}</w:p>"), false);
        let err = file
            .set("/body/p[2]/shape[1]", props! {Key::wire("fill")=>"red"})
            .unwrap_err();
        assert!(
            err.message().contains(reason) && err.message().contains("/body/p[2]"),
            "{err}"
        );
    }
    let file = open(
        &format!(
            "<w:p>{}</w:p>",
            DRAWING.replace("id=\"3\"", "id=\"2147483647\"")
        ),
        false,
    );
    assert!(file.add("/body", crate::NewNode::wire("shape")).is_err());
}

#[cfg(feature = "markdown")]
#[test]
fn drawing_shape_markdown_keeps_text_and_warns_about_graphics() {
    use crate::markdown::{MarkdownExport, MarkdownOptions, ToMarkdown};
    use std::sync::atomic::{AtomicUsize, Ordering};
    static WARNINGS: AtomicUsize = AtomicUsize::new(0);
    let file = crate::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .add("/body", crate::NewNode::wire("shape"))
        .unwrap()
        .into_file()
        .add(
            "/body",
            crate::NewNode::wire("textbox").prop(Key::wire("text"), "A & B"),
        )
        .unwrap()
        .into_file();
    assert!(doc_xml(&file).contains("<a:ln>"));
    let mut opts = MarkdownExport::new();
    opts.warning = Some(|w| {
        assert_eq!(w.code(), crate::Code::UnsupportedElement);
        WARNINGS.fetch_add(1, Ordering::Relaxed);
    });
    let output = file
        .export_markdown(&MarkdownOptions::new(), &opts)
        .unwrap();
    assert_eq!(WARNINGS.load(Ordering::Relaxed), 1);
    assert_eq!(output.text.trim(), r"A \& B");
    assert_eq!(file.to_markdown().unwrap(), output.text);
}

fn alternate_box() -> String {
    let story =
        "<w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Old</w:t></w:r></w:p></w:txbxContent>";
    let drawing = DRAWING[5..DRAWING.len() - 6]
        .replace(
            "<wps:bodyPr",
            &format!("<wps:txbx>{story}</wps:txbx><wps:bodyPr"),
        )
        .replace(
            "</wps:spPr>",
            r#"<a:solidFill><a:srgbClr val="ef2929"/></a:solidFill></wps:spPr>"#,
        );
    format!(
        r#"<w:p><w:r><w:t>Keep</w:t><m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:s="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="s">{drawing}</m:Choice><m:Fallback><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="Box" style="mso-width-percent:500;width:72pt;height:36pt;z-index:5" o:gfxdata="cached" stroked="f"><v:stroke color="blue" weight="2pt" joinstyle="round"/><v:textbox>{story}</v:textbox></v:shape></w:pict></m:Fallback></m:AlternateContent></w:r></w:p>"#
    )
}

#[test]
fn alternate_drawing_edits_both_copies_once() {
    for eager in [false, true] {
        let file = open(&alternate_box(), eager);
        let bytes = file.to_bytes().unwrap();
        let shape = "/body/p[1]/shape[1]";
        let textbox = "/body/textbox[1]";
        assert!(file.get("/body/textbox[2]").is_err());
        assert!(file.get("/body/p[2]").is_err());
        for (key, value) in [("width", "1in"), ("fill", "EF2929"), ("text", "Old")] {
            assert_eq!(put(&file, textbox, key, value).to_bytes().unwrap(), bytes);
        }
        let commit = file
            .edit(|tx| {
                tx.set(
                    shape,
                    props! {
                        Key::wire("width") => "2in",
                        Key::wire("anchor.x") => "-1.5pt",
                        Key::wire("alt") => "A & B",
                        Key::wire("fill") => "114477",
                        Key::wire("line.color") => "ABCDEF",
                        Key::wire("line.width") => "1pt"
                    },
                )?;
                tx.set(textbox, props! { Key::wire("text") => "New & improved" })?;
                Ok(())
            })
            .unwrap();
        let next = reopened(commit.file());
        let xml = doc_xml(&next);
        assert_eq!(xml.matches("New &amp; improved").count(), 2);
        assert_eq!(xml.matches("<w:b/>").count(), 2);
        assert_eq!(xml.matches("A &amp; B").count(), 2);
        assert!(!xml.contains("gfxdata") && !xml.contains("mso-width-percent"));
        for token in [
            "<w:t>Keep</w:t>",
            "width:144pt;height:36pt;z-index:5",
            "margin-left:-1.5pt",
            r#"cx="1828800""#,
            r##"fillcolor="#114477""##,
            r##"strokecolor="#ABCDEF""##,
            r#"strokeweight="1pt""#,
            r#"joinstyle="round""#,
            r#"w="12700""#,
            r#"val="114477""#,
        ] {
            assert!(xml.contains(token), "{token} in {xml}");
        }
        assert!(!xml.contains("blue") && !xml.contains("2pt\""));
        assert_eq!(
            next.get(textbox).unwrap().view().text().unwrap().as_deref(),
            Some("New & improved")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let rotated = put(&next, textbox, "rotation", "10");
        assert!(!doc_xml(&rotated).contains("<v:shape "));
        assert!(doc_xml(&rotated).contains("<m:Fallback><w:pict"));
        assert!(doc_xml(&put(&rotated, shape, "alt", "again")).contains(r#"descr="again""#));
    }
}

#[test]
fn alternate_drawing_refuses_ambiguous_branches_atomically() {
    let body = alternate_box();
    for bad in [
        body.replace("Requires=\"s\"", r#"xmlns:x="urn:future" Requires="s x""#),
        body.replace("<m:Fallback>", r#"<m:Choice Requires="wps"/><m:Fallback>"#),
        body.replace(
            "<v:stroke",
            "<m:AlternateContent><m:Choice Requires=\"wps\"/></m:AlternateContent><v:stroke",
        ),
        body.replace("<v:shape ", "<v:group><v:shape ")
            .replace("</v:shape>", "</v:shape></v:group>"),
        body.replace("<wps:bodyPr", "<a:chart/><wps:bodyPr"),
        body.replace("<wps:bodyPr", "<a:contentPart/><wps:bodyPr"),
    ] {
        let file = open(&bad, false);
        let original = file.to_bytes().unwrap();
        assert!(
            file.set("/body/textbox[1]", props! {Key::wire("alt")=>"changed"})
                .is_err()
        );
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn alternate_drawing_strict_choice_without_a_fallback() {
    let mut xml = doc_xml(&open(&alternate_box(), true))
        .replace(W, "http://purl.oclc.org/ooxml/wordprocessingml/main")
        .replace(
            "schemas.openxmlformats.org/drawingml/2006",
            "purl.oclc.org/ooxml/drawingml",
        );
    xml.replace_range(
        xml.find("<m:Fallback>").unwrap()..xml.find("</m:AlternateContent>").unwrap(),
        "",
    );
    let file = crate::open_bytes(package(&xml, None)).unwrap();
    let next = put(&file, "/body/textbox[1]", "text", "Strict");
    assert_eq!(doc_xml(&next).matches("Strict").count(), 1);
    let result = put(&next, "/body/p[1]/shape[1]", "line.color", "112233");
    assert!(doc_xml(&result).contains("http://purl.oclc.org/ooxml/drawingml/main"));
    assert!(!doc_xml(&result).contains("drawingml/2006"));
}

#[test]
fn alternate_drawing_word_story_has_one_address() {
    let file = super::open("microsoft-office/word/word-visual-objects.docx");
    let path = "/body/textbox[1]";
    let text = "SHAPE_TEXTBOX_007\nNative rounded rectangle";
    assert_eq!(
        file.get(path).unwrap().view().text().unwrap().as_deref(),
        Some(text)
    );
    assert_eq!(
        put(&file, path, "text", text).to_bytes().unwrap(),
        file.to_bytes().unwrap()
    );
    let edited = reopened(&put(&file, path, "text", "Updated"));
    assert_eq!(
        edited.get(path).unwrap().view().text().unwrap().as_deref(),
        Some("Updated")
    );
    let xml = doc_xml(&edited);
    assert_eq!(xml.matches(">Updated<").count(), 2);
    assert!(!xml.contains("SHAPE_TEXTBOX_007"));
    assert!(!xml.contains("Native rounded rectangle"));
}

#[test]
fn alternate_drawing_rewrites_each_story_or_neither() {
    let path = "/body/textbox[1]";
    let body = alternate_box().replace("<w:t>Old</w:t>", "<w:t>A</w:t><w:br/><w:t>B</w:t>");
    let file = open(&body, false);
    assert_eq!(
        put(&file, path, "text", "A\nB").to_bytes().unwrap(),
        file.to_bytes().unwrap()
    );
    let next = put(&file, path, "text", "First\nSecond");
    assert_eq!(doc_xml(&next).matches(">Second<").count(), 2);
    let mixed = body.replace(
        "<v:textbox><w:txbxContent>",
        "<v:textbox><w:txbxContent><w:tbl/>",
    );
    let blocked = open(&mixed, false);
    let old = blocked.to_bytes().unwrap();
    assert!(
        blocked
            .set(
                path,
                props! {Key::wire("text")=>"New",Key::wire("alt")=>"New"}
            )
            .is_err()
    );
    assert_eq!(blocked.to_bytes().unwrap(), old);
}
