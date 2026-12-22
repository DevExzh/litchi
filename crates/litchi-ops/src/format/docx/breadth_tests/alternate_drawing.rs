use super::{DRAWING, Key, W, doc_xml, open, package, props, put, reopened};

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
    let file = super::super::open("microsoft-office/word/word-visual-objects.docx");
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
