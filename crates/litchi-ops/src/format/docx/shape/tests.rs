//! Shape and text box edits through the DOCX adapter.

use super::{DRAWING, OLE, PICTURE, REV, doc_xml, document, open, package, put, reopened, values};
use crate::{Key, props};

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
