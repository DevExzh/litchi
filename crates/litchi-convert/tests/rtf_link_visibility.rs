//! Visibility belongs to the cached field runs, independently of the link target.
#![cfg(all(feature = "rtf", feature = "odt"))]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};
use roxmltree::{Document, Node};

fn attr<'a>(node: Node<'a, '_>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|a| a.name() == name)
        .map(|a| a.value())
}

// Use the actual exported runs. The split between runs can change on export.
fn label(xml: &str, docx: bool, nested: bool) -> (String, String) {
    let tree = Document::parse(xml).unwrap();
    let mut all = String::new();
    let mut visible = String::new();
    // DOCX uses field delimiters for links containing tracked result runs.
    let mut hyperlink = false;
    let mut in_result = false;
    for text in tree.descendants() {
        if docx && text.has_tag_name("instrText") {
            hyperlink = text
                .text()
                .is_some_and(|s| s.trim_start().starts_with("HYPERLINK"));
        }
        if docx && text.has_tag_name("fldChar") {
            in_result = hyperlink && attr(text, "fldCharType") == Some("separate");
        }
        if !text.is_text() {
            continue;
        }
        let Some(parent) = text.parent_element() else {
            continue;
        };
        if docx && !parent.has_tag_name("t") {
            continue;
        }
        let link = if docx { "hyperlink" } else { "a" };
        if !(in_result || text.ancestors().any(|n| n.has_tag_name(link)) || nested && docx) {
            continue;
        }
        let hidden = if docx {
            let run = text.ancestors().find(|n| n.has_tag_name("r")).unwrap();
            run.descendants()
                .any(|n| n.has_tag_name("vanish") && !matches!(attr(n, "val"), Some("0" | "false")))
        } else {
            text.ancestors()
                .filter(|n| n.has_tag_name("span"))
                .any(|span| {
                    tree.descendants()
                        .filter(|n| {
                            n.has_tag_name("style") && attr(*n, "name") == attr(span, "style-name")
                        })
                        .any(|style| {
                            style
                                .descendants()
                                .any(|n| attr(n, "display") == Some("none"))
                        })
                })
        };
        let s = text.text().unwrap();
        all.push_str(s);
        if !hidden {
            visible.push_str(s);
        }
    }
    (all, visible)
}

const STYLES: &str = r"{\stylesheet{\s0 Normal;}{\s1\v HideParagraph;}{\*\cs2\v Hide;}{\*\cs3\sbasedon2 Derived;}{\*\cs4\sbasedon2\v0 Restored;}}";

fn check(story: &str, outer: &str, result: &str, full: &str, shown: &str) {
    let link = format!(
        r#"{{{outer}{{\field{{\*\fldinst HYPERLINK "http://q/"}}{{\fldrslt {result}}}}}}}"#
    );
    let source = format!(r"{{\rtf1\ansi{STYLES}{}}}", story.replace('@', &link));
    let nested = result.contains(r"\field");
    for target in [FileFormat::Docx, FileFormat::Odt] {
        let out = convert(source.as_bytes(), target, &Options::new()).unwrap();
        if result.contains(r"\mmath") {
            assert!(out.report.findings_in(Category::Equations).any(|f| {
                matches!(&f.reason, Reason::OmittedEquations { count: 1, first } if first.contains("field result"))
            }));
        }
        let xml = if target == FileFormat::Docx {
            let package = litchi_docx::Package::from_bytes(&out.output).unwrap();
            let part = if story.contains(r"\header") {
                "/word/header1.xml"
            } else if story.contains(r"\footnote") {
                "/word/footnotes.xml"
            } else {
                "/word/document.xml"
            };
            package.part_xml(part).unwrap().unwrap().to_vec()
        } else {
            if nested && !shown.contains('1') {
                assert!(
                    out.report
                        .findings_in(Category::Fields)
                        .any(|f| f.reason == Reason::CachedValueOnly)
                );
            }
            let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
            package
                .get_file(if story.contains(r"\header") {
                    "styles.xml"
                } else {
                    "content.xml"
                })
                .unwrap()
        };
        let xml = std::str::from_utf8(&xml).unwrap();
        if target == FileFormat::Docx && result.contains(r"\deleted") {
            assert!(xml.contains("<w:delText>Old</w:delText>"), "{xml}");
        }
        let (all, visible) = label(xml, target == FileFormat::Docx, nested);
        assert_eq!(
            (all.as_str(), visible.as_str()),
            (full, shown),
            "{source} => {target:?}\n{xml}"
        );
    }
}

const CASES: &[(&str, &str, &str, &str)] = &[
    (r"\v ", "Lab", "Lab", ""),
    (r"\v ", r"\v0 A{\mmath{\*\moMath{\mr E}}}Z", "AZ", "AZ"),
    ("", r"{\v Lab}", "Lab", ""),
    ("", r"A{\v B}C", "ABC", "AC"),
    ("", r"A{\v S{\v0 B}{\plain C}T}Z", "ASBCTZ", "ABCZ"),
    (r"\v ", r"{\v0 A}B", "AB", "A"),
    ("", r"A{\v \u945?}Z", "AαZ", "AZ"),
    ("", r"{\v A}{\mmath{\*\moMath{\mr E}}}B", "AB", "B"),
    ("", r"A{\mmath{\*\moMath{\mr\v E}}}B", "AB", "AB"),
    ("", r"A{\v B}{\pict\pngblip 89504e47}C", "ABC", "AC"),
    (
        "",
        r"A{\v B}{\object{\*\objclass P}{\*\objdata 01}{\result C}}",
        "ABC",
        "AC",
    ),
    ("", r"A{\object{\result {\v B}}}C", "ABC", "AC"),
    ("", r"{\v A}{\deleted Old}{\revised New}", "ANew", "New"),
    ("", r"A{\cs2 B}C", "ABC", "AC"),
    ("", r"A{\cs3 B}C", "ABC", "AC"),
    (r"\cs2 ", r"S{\v0 A}T", "SAT", "A"),
    (r"\s1 ", r"S{\v0 A}T", "SAT", "A"),
    ("", r"A{\cs2\v0 B}C", "ABC", "ABC"),
    (r"\cs2\v0 ", "A", "A", "A"),
    (r"\cs2 ", r"A{\plain B}C", "ABC", "B"),
    ("", r"A{\cs4 B}C", "ABC", "ABC"),
];

#[test]
fn rtf_link_visibility_in_stories() {
    for story in [
        r"\pard a@b\par",
        r"\pard a\par\trowd\cellx9000\pard\intbl c@d\cell\row\pard b\par",
        r"{\header a@b\par}\pard X\par",
    ] {
        for &(outer, result, full, shown) in CASES {
            check(story, outer, result, full, shown);
        }
    }
}

#[test]
fn rtf_link_visibility_in_notes() {
    for &(outer, result, full, shown) in CASES {
        check(
            r"\pard X{\footnote\pard\plain a@b}Y\par",
            outer,
            result,
            full,
            shown,
        );
    }
}

#[test]
fn rtf_nested_fields_inherit_the_label_visibility_at_their_position() {
    for (outer, result, shown) in [
        (
            r"\v ",
            r"\v0 A{\field{\*\fldinst PAGE}{\fldrslt 1}}Z",
            "A1Z",
        ),
        ("", r"A{\v {\field{\*\fldinst PAGE}{\fldrslt 1}}}Z", "AZ"),
    ] {
        check(r"\pard @\par", outer, result, "A1Z", shown);
    }
}

#[test]
fn rtf_hidden_link_runs_survive_binary_word() {
    for (outer, result, full, shown) in [
        (r"\v ", "Lab", "Lab", ""),
        ("", r"A{\v B}C", "ABC", "AC"),
        ("", r"A{\cs2 B}C", "ABC", "AC"),
        ("", r"A{\v X{\v0 Y}Z}B", "AXYZB", "AYB"),
    ] {
        let rtf = format!(
            r#"{{\rtf1\ansi{STYLES}\pard a{{{outer}{{\field{{\*\fldinst HYPERLINK "http://q/"}}{{\fldrslt {result}}}}}}}b\par}}"#
        );
        let doc = convert(rtf.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
        let docx = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
        let package = litchi_docx::Package::from_bytes(&docx.output).unwrap();
        let xml = package.part_xml("/word/document.xml").unwrap().unwrap();
        let (all, visible) = label(std::str::from_utf8(&xml).unwrap(), true, false);
        assert_eq!((all.as_str(), visible.as_str()), (full, shown), "{rtf}");
    }
}

#[test]
fn visible_override_is_explicit_inside_a_hidden_paragraph_style() {
    let rtf = format!(
        r#"{{\rtf1\ansi{STYLES}\pard\s1 a{{\field{{\*\fldinst HYPERLINK "http://q/"}}{{\fldrslt A{{\v0 Open}}B}}}}b\par}}"#
    );
    let docx = convert(rtf.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let docx = litchi_docx::Package::from_bytes(&docx.output).unwrap();
    let bytes = docx.part_xml("/word/document.xml").unwrap().unwrap();
    let tree = Document::parse(std::str::from_utf8(&bytes).unwrap()).unwrap();
    let run = tree
        .descendants()
        .find(|n| n.has_tag_name("t") && n.text() == Some("Open"))
        .unwrap()
        .parent_element()
        .unwrap();
    assert!(
        run.descendants()
            .any(|n| n.has_tag_name("vanish") && attr(n, "val") == Some("0"))
    );

    let odt = convert(rtf.as_bytes(), FileFormat::Odt, &Options::new()).unwrap();
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(odt.output).unwrap();
    let bytes = package.get_file("content.xml").unwrap();
    let tree = Document::parse(std::str::from_utf8(&bytes).unwrap()).unwrap();
    let run = tree
        .descendants()
        .find(|n| n.has_tag_name("span") && n.text() == Some("Open"))
        .unwrap();
    let style = tree
        .descendants()
        .find(|n| n.has_tag_name("style") && attr(*n, "name") == attr(run, "style-name"))
        .unwrap();
    assert!(
        style
            .descendants()
            .any(|n| attr(n, "display") == Some("true"))
    );
}
