//! Markdown export of DrawingML shapes in a Word run.

use super::{arg, expect, markdown_docx};

const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const TEXT: &str = "<w:p><w:r><w:t>box</w:t></w:r></w:p>";

fn drawing(id: u32, story: &str) -> String {
    let content = if story.is_empty() {
        String::new()
    } else {
        format!("<wps:txbx><w:txbxContent>{story}</w:txbxContent></wps:txbx>")
    };
    format!(
        r#"<w:drawing xmlns:wps="{WPS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:inline>
        <wp:extent cx="914400" cy="457200"/><wp:docPr id="{id}" name="Shape {id}"/>
        <a:graphic><a:graphicData uri="{WPS}"><wps:wsp><wps:cNvSpPr/><wps:spPr/>{content}<wps:bodyPr/>
        </wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>"#
    )
}

fn paragraph(run: &str) -> String {
    format!("<w:p><w:r>{run}</w:r></w:p>")
}

#[test]
fn equations_stay_math_in_direct_alternate_and_mixed_boxes() {
    let dir = tempfile::tempdir().unwrap();
    let equation = r#"<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>
        <m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>
        </m:oMath></w:p>"#;
    let direct = drawing(1, equation);
    let alternate = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:wps="{WPS}"><mc:Choice Requires="wps">{direct}</mc:Choice>
        <mc:Fallback><w:pict><v:rect><v:textbox><w:txbxContent>{TEXT}</w:txbxContent></v:textbox>
        </v:rect></w:pict></mc:Fallback></mc:AlternateContent>"#
    );
    for run in [direct, alternate, drawing(1, &format!("{TEXT}{equation}"))] {
        let path = markdown_docx(dir.path(), &paragraph(&run), "png", &[]);
        assert_eq!(
            expect(0, ["markdown", arg(&path)]).stdout.trim(),
            r"$\frac{a}{b}x^{2}$"
        );
    }
}

#[test]
fn each_box_separates_from_neighbors_and_surrounding_words() {
    let dir = tempfile::tempdir().unwrap();
    let first = drawing(1, TEXT);
    let second = drawing(
        2,
        &paragraph("<w:rPr><w:b/></w:rPr><w:t>A</w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t>"),
    );
    for boundary in ["", "</w:r><w:r>"] {
        let run =
            format!("<w:t>lead</w:t>{boundary}{first}{boundary}{second}{boundary}<w:t>tail</w:t>");
        let path = markdown_docx(dir.path(), &paragraph(&run), "png", &[]);
        assert_eq!(
            expect(0, ["markdown", arg(&path)]).stdout.trim(),
            "lead\n\nbox\n\nA\tB\nC\n\ntail"
        );
    }
}

#[test]
fn complex_stories_do_not_become_empty_or_partial_text() {
    let dir = tempfile::tempdir().unwrap();
    let nested = paragraph(&drawing(2, TEXT));
    for story in [
        format!("{TEXT}{nested}"),
        nested,
        format!(r#"{TEXT}<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p>"#),
        paragraph("<w:fldChar w:fldCharType=\"begin\"/>"),
    ] {
        let path = markdown_docx(dir.path(), &paragraph(&drawing(1, &story)), "png", &[]);
        let result = expect(5, ["markdown", arg(&path)]);
        assert!(result.stdout.is_empty());
        assert!(result.stderr.contains("unsupported_element"));
    }
}

#[test]
fn omissions_are_counted_once_in_text_and_json() {
    let dir = tempfile::tempdir().unwrap();
    let boxes = format!("{}{}", drawing(1, ""), drawing(2, ""));
    let path = markdown_docx(dir.path(), &paragraph(&boxes), "png", &[]);
    let run = expect(0, ["markdown", arg(&path)]);
    let message = "skipped 2 DOCX drawing shapes without text";
    assert!(run.stdout.is_empty());
    assert_eq!(run.stderr.lines().count(), 1);
    assert!(run.stderr.contains(message));

    let report = expect(0, ["markdown", arg(&path), "--json"]).json();
    assert_eq!(report["text"], "");
    assert_eq!(report["warnings"][0]["error"], message);
    assert_eq!(report["warnings"][0]["code"], "unsupported_element");
    let output = dir.path().join("out.md");
    let saved = expect(
        0,
        ["markdown", arg(&path), "--json", "--output", arg(&output)],
    )
    .json();
    assert_eq!(saved["warnings"], report["warnings"]);
    assert!(saved["path"].is_string());

    let path = markdown_docx(dir.path(), &paragraph(&drawing(1, TEXT)), "png", &[]);
    assert!(
        expect(0, ["markdown", arg(&path), "--json"])
            .json()
            .is_string()
    );
}
