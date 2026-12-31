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

const BOX_PATH: &str = "/body/textbox[1]";

#[test]
fn moving_a_line_cannot_leave_absolute_endpoints_behind() {
    for name in ["line", "curve", "polyline"] {
        let body = alternate_box()
            .replace("v:shape", &format!("v:{name}"))
            .replace(
                "id=\"Box\"",
                r#"id="Box" from="1pt,2pt" to="10pt,20pt" points="1pt,2pt 10pt,20pt""#,
            );
        let changed = put(&open(&body, false), BOX_PATH, "anchor.x", "200pt");
        let xml = doc_xml(&changed);
        assert!(xml.contains(">2540000</wp:posOffset>"));
        assert!(!xml.contains(&format!("<v:{name} ")), "{name}");
        assert!(xml.contains("<m:Fallback><w:pict"));
    }
}

#[test]
fn unchanged_paint_preserves_both_opacities() {
    let body=alternate_box()
        .replace(r#"<a:srgbClr val="ef2929"/>"#, r#"<a:srgbClr val="ef2929"><a:alpha val="50000"/></a:srgbClr>"#)
        .replace("</wps:spPr>",r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"><a:alpha val="50000"/></a:srgbClr></a:solidFill></a:ln></wps:spPr>"#)
        .replace("<v:stroke ",r#"<v:fill opacity="32896f"/><v:stroke opacity="32896f" "#);
    let file = open(&body, false);
    for (key, color) in [("fill", "EF2929"), ("line.color", "0000FF")] {
        let xml=doc_xml(&file.set(BOX_PATH,props!{Key::wire(key)=>color,Key::wire("line.width")=>"2pt", Key::wire("alt")=>"Q"}).unwrap());
        assert_eq!(xml.matches("<a:alpha ").count(), 2);
        assert_eq!(xml.matches("opacity=").count(), 2, "{key}");
        let changed = doc_xml(&put(&file, BOX_PATH, key, "AA1122"));
        assert_eq!(changed.matches("opacity=").count(), 1);
    }
}

#[test]
fn a_new_solid_color_is_opaque_however_the_old_paint_was_stored() {
    for paint in [
        r#"<a:noFill/>"#,
        r#"<a:blipFill><a:blip><a:alphaModFix amt="50000"/></a:blip><a:stretch/></a:blipFill>"#,
    ] {
        let body = alternate_box()
            .replace(
                r#"<a:solidFill><a:srgbClr val="ef2929"/></a:solidFill>"#,
                paint,
            )
            .replace("<v:stroke ", r#"<v:fill opacity=".5"/><v:stroke "#);
        let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "fill", "AA1122"));
        assert!(!xml.contains("opacity="), "{paint}");
        assert!(xml.to_ascii_uppercase().contains("FILLCOLOR=\"#AA1122\""));
    }
}

#[test]
fn unchanged_properties_do_not_discard_legacy_shape() {
    let file = open(&alternate_box(), false);
    for (key, value) in [("geometry", "Rect"), ("wrap", "square"), ("rotation", "0")] {
        let edited = file
            .set(
                BOX_PATH,
                props! {Key::wire(key)=>value,Key::wire("width")=>"100pt"},
            )
            .unwrap();
        assert!(doc_xml(&edited).contains("width:100pt"), "{key}");
    }
}

#[test]
fn spelling_marks_survive_in_both_stories() {
    let body = alternate_box()
        .replace(
            "<w:p><w:r><w:rPr>",
            r#"<w:p><w:proofErr w:type="spellStart"/><w:r><w:rPr>"#,
        )
        .replace(
            "</w:r></w:p></w:txbxContent>",
            r#"</w:r><w:proofErr w:type="spellEnd"/></w:p></w:txbxContent>"#,
        );
    let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "text", "Corrected"));
    assert_eq!(xml.matches("proofErr").count(), 4);
    assert_eq!(xml.matches(">Corrected<").count(), 2);
}

#[test]
fn soft_breaks_keep_their_paragraph_when_another_line_changes() {
    let body = alternate_box()
        .replace("<w:t>Old</w:t>", "<w:t>a</w:t><w:br/><w:t>b</w:t>")
        .replace(
            "</w:txbxContent>",
            "<w:p><w:r><w:t>c</w:t></w:r></w:p></w:txbxContent>",
        );
    for text in ["a\nb\nD", "longer\nb\nD"] {
        let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "text", text));
        assert_eq!(xml.matches("<w:br/>").count(), 2);
        assert_eq!(xml.matches("<w:p>").count(), 5);
    }
}

#[test]
fn extra_paragraphs_inherit_local_formatting_without_copying_identity() {
    let body = alternate_box().replace(
        "<w:p><w:r><w:rPr>",
        r#"<w:p w:rsidR="01020304"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr>"#,
    );
    let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "text", "Old\nNew"));
    assert_eq!(xml.matches("center").count(), 4);
    assert_eq!(xml.matches("<w:b/>").count(), 4);
    assert_eq!(xml.matches("rsidR").count(), 2);
}

#[test]
fn changing_origins_removes_conflicting_wrap_anchors() {
    let body=alternate_box().replace("</v:shape>",r#"<word:wrap xmlns:word="urn:schemas-microsoft-com:office:word" type="square" anchorx="page" anchory="margin"/></v:shape>"#);
    let file = put(&open(&body, false), BOX_PATH, "hRelative", "column");
    let xml = doc_xml(&file);
    assert!(!xml.contains("anchorx="));
    assert!(xml.contains(r#"anchory="margin""#));
    assert!(!doc_xml(&put(&file, BOX_PATH, "vRelative", "page")).contains("anchory="));
}

#[test]
fn a_solid_fill_clears_the_office_gradient_override() {
    let body = alternate_box().replace(
        "<v:stroke",
        r#"<v:fill type="gradient"><o:fill type="gradientUnscaled"/></v:fill><v:stroke"#,
    );
    let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "fill", "00CCAA"));
    assert!(!xml.contains("gradient"));
    assert!(xml.contains(r#"<v:fill type="solid">"#));
}

#[test]
fn changing_alt_text_preserves_a_picture_fallback() {
    let image = r#"<v:imagedata r:id="rId9"/>"#;
    let mut body = alternate_box();
    body.replace_range(
        body.find("<v:stroke").unwrap()..body.find("</v:shape>").unwrap(),
        image,
    );
    let xml = doc_xml(&put(&open(&body, false), BOX_PATH, "alt", "Caption"));
    assert!(xml.contains(image) && xml.contains(r#"alt="Caption""#));
}

#[test]
fn percentage_offsets_explain_the_refusal() {
    let body=alternate_box().replace("<wp:posOffset>-63500</wp:posOffset>",r#"<wp14:pctPosHOffset xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing">10000</wp14:pctPosHOffset>"#);
    let file = open(&body, false);
    let error = file
        .set(BOX_PATH, props! {Key::wire("anchor.x")=>"2pt"})
        .unwrap_err();
    assert!(error.to_string().contains("percentage"), "{error}");
}

#[test]
fn changing_box_text_only_lists_boxes_for_selection() {
    use super::super::super::shape::BOX_READS;
    let file = open(&alternate_box(), false);
    BOX_READS.set(0);
    let result = put(&file, BOX_PATH, "text", "changed");
    assert_eq!(BOX_READS.get(), 1);
    assert_eq!(doc_xml(&result).matches(">changed<").count(), 2);
}

#[test]
fn alternate_text_box_paragraphs_are_one_story() {
    for eager in [false, true] {
        let file = open(&alternate_box(), eager);
        let bytes = file.to_bytes().unwrap();
        let path = "/body/textbox[1]/p[1]";
        let commit = file
            .edit(|edit| {
                edit.set(
                    path,
                    props! { Key::wire("align")=>"center", Key::wire("italic")=>true },
                )?;
                let added = edit.add(
                    "/body/textbox[1]",
                    crate::NewNode::wire("paragraph")
                        .prop(Key::wire("text"), "Second")
                        .prop(Key::wire("size"), "14pt"),
                )?;
                assert_eq!(added.to_string(), "/body/textbox[1]/p[2]");
                edit.set(
                    &added,
                    props! { Key::wire("text")=>"Last", Key::wire("bold")=>true },
                )?;
                Ok(())
            })
            .unwrap();
        let next = reopened(commit.file());
        let xml = doc_xml(&next);
        for snippet in [">Old<", ">Last<", "<w:i", "center"] {
            assert_eq!(xml.matches(snippet).count(), 2, "{snippet} in {xml}");
        }
        assert!(!xml.contains("gfxdata"));
        assert_eq!(super::values(&next, path)["align"], "center");
        assert_eq!(
            super::values(&next, "/body/textbox[1]/p[2]/r[1]")["bold"],
            "true"
        );
        assert_eq!(
            next.query("/body/textbox[1]/p")
                .unwrap()
                .collect::<crate::Result<Vec<_>>>()
                .unwrap()
                .len(),
            2
        );
        assert_eq!(
            put(&next, path, "italic", "true").to_bytes().unwrap(),
            next.to_bytes().unwrap()
        );
        let removed = next.remove(path).unwrap();
        assert!(!doc_xml(&removed).contains(">Old<"));
        assert_eq!(
            removed.get(path).unwrap().view().text().unwrap().as_deref(),
            Some("Last")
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
    }
}

#[test]
fn a_box_and_its_paragraphs_come_from_one_read() {
    use super::super::super::shape::BOX_READS;
    let file = open(&alternate_box(), false);
    BOX_READS.set(0);
    for selector in ["textbox", "/body/textbox[1]/p"] {
        assert_eq!(file.query(selector).unwrap().count(), 1);
    }
    file.get("/body/textbox[1]/p[1]").unwrap();
    assert_eq!(BOX_READS.get(), 1);
}

#[test]
fn copies_that_differ_are_named_in_the_refusal() {
    let body = alternate_box();
    let last = body.rfind("<w:p>").unwrap();
    let mut text = body.clone();
    text.replace_range(last.., &body[last..].replace("Old", "Other"));
    let mut count = body.clone();
    count.insert_str(
        body.find("</w:txbxContent>").unwrap(),
        "<w:p><w:r><w:t>B</w:t></w:r></w:p>",
    );
    for (body, path) in [
        (text, "/body/textbox[1]/p[1]"),
        (count, "/body/textbox[1]/p[2]"),
    ] {
        let error = open(&body, false)
            .set(path, props! {Key::wire("bold")=>true})
            .unwrap_err();
        let cause = std::error::Error::source(&error).unwrap().to_string();
        assert!(cause.contains("copies of the text box differ"), "{cause}");
    }
}

fn child_paths(file: &crate::File) -> Vec<String> {
    let node = file.get(BOX_PATH).unwrap();
    let paths: Vec<_> = node
        .view()
        .children()
        .map(|child| child.unwrap().path().to_string())
        .collect();
    assert_eq!(node.view().child_count().unwrap(), Some(paths.len() as u32));
    for path in &paths {
        file.get(path.as_str())
            .unwrap_or_else(|e| panic!("{path}: {e}"));
    }
    paths
}

#[test]
fn a_grouped_drawing_lists_the_paragraphs_of_every_shape() {
    let shape = |text: &str| {
        format!(
            "<wps:wsp><wps:txbx><w:txbxContent>{text}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
        )
    };
    let p = |text: &str| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
    let (start, end) = (
        DRAWING.find("<wps:wsp").unwrap(),
        DRAWING.rfind("</wps:wsp>").unwrap(),
    );
    let body = format!(
        "<w:p>{}<g:wgp xmlns:g=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" \
         xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">{}{}</g:wgp>{}</w:p>",
        &DRAWING[..start],
        shape(&(p("g1") + &p("g2"))),
        shape(&p("g3")),
        &DRAWING[end + "</wps:wsp>".len()..],
    );
    let file = open(&body, false);
    assert_eq!(child_paths(&file).len(), 3);
    for (index, text) in ["g1", "g2", "g3"].iter().enumerate() {
        let path = format!("{BOX_PATH}/p[{}]", index + 1);
        let node = file.get(path.as_str()).unwrap();
        assert_eq!(node.view().text().unwrap().as_deref(), Some(*text));
        assert!(
            file.set(path.as_str(), props! {Key::wire("bold")=>true})
                .is_err()
        );
        assert!(file.remove(path.as_str()).is_err());
    }
}

#[test]
fn a_text_box_lists_only_children_that_paths_reach() {
    let table = "<w:tbl><w:tblPr/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    let control = "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>";
    let body = alternate_box().replace(
        "<w:txbxContent>",
        &format!("<w:txbxContent>{table}{control}"),
    );
    assert_eq!(
        child_paths(&open(&body, false)),
        [format!("{BOX_PATH}/tbl[1]"), format!("{BOX_PATH}/p[1]")]
    );
}

#[test]
fn edits_beside_an_equation_change_the_named_paragraph() {
    let equation = r#"<w:p><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></m:oMathPara></w:p>"#;
    let body = alternate_box().replace("<w:txbxContent>", &format!("<w:txbxContent>{equation}"));
    let file = open(&body, false);
    let path = format!("{BOX_PATH}/p[1]");
    assert_eq!(child_paths(&file), [path.as_str()]);

    let set = put(&file, &path, "align", "center");
    assert_eq!(super::values(&set, &path)["align"], "center");
    let commit = file
        .add(
            BOX_PATH,
            crate::NewNode::wire("paragraph").prop(Key::wire("text"), "Second"),
        )
        .unwrap();
    let added = commit.path.to_string();
    assert_eq!(added, format!("{BOX_PATH}/p[2]"));
    let node = commit.file.get(added.as_str()).unwrap();
    assert_eq!(node.view().text().unwrap().as_deref(), Some("Second"));

    let xml = doc_xml(&commit.file.remove(&path).unwrap());
    assert!(!xml.contains(">Old<"));
    assert_eq!(xml.matches("<m:t>q<").count(), 2);
}

#[test]
fn unsupported_box_children_are_named_on_text_edits() {
    for (tag, reason) in [
        ("<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>", "table"),
        (
            "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
            "content control",
        ),
    ] {
        let body = alternate_box().replace("<w:txbxContent>", &format!("<w:txbxContent>{tag}"));
        let file = open(&body, false);
        let add = file.add(BOX_PATH, crate::NewNode::wire("paragraph"));
        let format = file.set("/body/textbox[1]/p[1]", props! {Key::wire("bold")=>true});
        let check = |error: crate::Error| {
            assert!(
                error.message().contains(BOX_PATH) && error.message().contains(reason),
                "{error}"
            );
        };
        if reason == "table" {
            for edited in [&add.unwrap().file, &format.unwrap()] {
                assert_eq!(doc_xml(edited).matches(tag).count(), 2);
            }
        } else {
            check(add.unwrap_err());
            check(format.unwrap_err());
        }
        check(
            file.set(BOX_PATH, props! {Key::wire("text")=>"new"})
                .unwrap_err(),
        );
        check_box_warning(&file);
    }
}

#[test]
fn text_box_inline_content_survives_a_warned_text_set() {
    for inline in [
        r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
        r#"<w:hyperlink w:anchor="Test"><w:r><w:t>x</w:t></w:r></w:hyperlink>"#,
        r#"<w:ins w:id="1" w:author="Ann"><w:r><w:t>x</w:t></w:r></w:ins>"#,
        "<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>",
    ] {
        let body = alternate_box().replace(
            "<w:txbxContent><w:p>",
            &format!("<w:txbxContent><w:p>{inline}"),
        );
        let changed = check_box_warning(&open(&body, false));
        assert_eq!(changed.matches(inline).count(), 2);
    }
}

fn check_box_warning(file: &crate::File) -> String {
    let items = crate::batch::from_bytes(
        br#"[{"command":"set","path":"/body/textbox[1]","props":{"Text":"new","alt":"Note"}}]"#,
        &Default::default(),
    )
    .unwrap();
    let error = file.batch(&items, crate::BatchMode::Atomic).unwrap_err();
    assert_eq!(error.property_wire(), Some("Text"));
    for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
        let options = crate::batch::Options::new()
            .mode(mode)
            .unsupported(crate::batch::Unsupported::Warn);
        let commit = file.batch_with(&items, &options).unwrap();
        let crate::ItemResult::Applied(result) = &commit.value()[0] else {
            panic!("{:?}", commit.value());
        };
        assert_eq!(result.warnings.len(), 1);
        assert_eq!(result.warnings[0].property_wire(), Some("Text"));
        assert!(
            doc_xml(commit.file()).contains(r#"descr="Note""#),
            "{mode:?}"
        );
    }
    doc_xml(
        file.apply_with(
            &items[0],
            &crate::batch::Options::new().unsupported(crate::batch::Unsupported::Warn),
        )
        .unwrap()
        .file(),
    )
}

#[test]
fn a_warning_skips_only_the_blocked_box_of_a_selection() {
    let linked = alternate_box().replace(
        "<w:txbxContent><w:p>",
        "<w:txbxContent><w:p><w:hyperlink w:anchor=\"here\"><w:r><w:t>link</w:t></w:r></w:hyperlink>",
    );
    let file = open(&linked, false)
        .add(
            "/body",
            crate::NewNode::wire("textbox").prop(Key::wire("text"), "plain"),
        )
        .unwrap()
        .into_file();
    let items = crate::batch::from_bytes(
        br#"[{"command":"set","path":"/body/textbox[text!=new]","props":{"alt":"Note","TeXt":"new"}}]"#,
        &Default::default(),
    ).unwrap();
    let options = crate::batch::Options::new().unsupported(crate::batch::Unsupported::Warn);
    let commit = file.apply_with(&items[0], &options).unwrap();
    let [issue] = &*commit.value().warnings else {
        panic!("expected one warning")
    };
    assert_eq!(issue.property_wire(), Some("TeXt"));
    assert!(issue.message().contains(BOX_PATH));
    let xml = doc_xml(commit.file());
    assert!(xml.contains(">link<") && xml.contains(">new<") && !xml.contains(">plain<"));
    assert_eq!(xml.matches(r#"descr="Note""#).count(), 2);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn drawing_errors_name_the_wire_key() {
    let file = open(&alternate_box(), false);
    for (key, value, code) in [
        ("WiDth", "garbage", crate::Code::InvalidValue),
        ("ShAdOw", "true", crate::Code::UnsupportedProperty),
        ("GeOmEtRy", "garbage", crate::Code::InvalidValue),
    ] {
        let err = file
            .set(
                BOX_PATH,
                props! {Key::wire(key)=>value,Key::wire("alt")=>"Note"},
            )
            .unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some(key));
    }
}
