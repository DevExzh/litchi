//! Native Office math at RTF story offsets.
#![cfg(feature = "rtf")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};

const WORD: &[u8] = include_bytes!("../../../test-data/equations/word/forms.rtf");
const DOCX: &[u8] = include_bytes!("../../../test-data/equations/word/forms.docx");

fn part_xml(file: &litchi_docx::Package, part: &str) -> String {
    let bytes = file
        .part_xml(&format!("/word/{part}.xml"))
        .unwrap()
        .unwrap();
    std::str::from_utf8(&bytes).unwrap().to_owned()
}

#[test]
fn word_rtf_equations_reach_the_word_writers() {
    let out = convert(WORD, FileFormat::Docx, &Options::new()).unwrap();
    let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let xml = part_xml(&file, "document");
    let doc = roxmltree::Document::parse(&xml).unwrap();
    assert_eq!(
        doc.descendants()
            .filter(|n| n.has_tag_name("oMath"))
            .count(),
        9
    );
    assert!(
        !out.report
            .findings_in(Category::Equations)
            .any(|f| matches!(f.reason, Reason::OmittedEquations { .. }))
    );
    for input in [WORD, DOCX] {
        let out = convert(input, FileFormat::Doc, &Options::new()).unwrap();
        let file = litchi_doc::Package::from_bytes(&out.output).unwrap();
        let doc = file.document();
        let count = doc
            .body_blocks()
            .unwrap()
            .elements()
            .unwrap()
            .into_iter()
            .map(|e| match e {
                litchi_doc::Element::Paragraph(p) => p
                    .runs()
                    .unwrap()
                    .iter()
                    .filter(|r| r.has_mtef_equation())
                    .count(),
                _ => 0,
            })
            .sum::<usize>();
        assert_eq!(count, 9);
    }
}

#[test]
fn a_bad_equation_does_not_displace_its_neighbours() {
    let input = br"{\rtf1 A{\mmath{\mr x}}{\mmath{\extension}}B{\mmath{\mr z}}C}";
    let out = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let xml = part_xml(&file, "document");
    let mut rest = xml.as_str();
    for part in [">A<", ">x<", ">B<", ">z<", ">C<"] {
        rest = rest
            .split_once(part)
            .unwrap_or_else(|| panic!("{part} missing in {xml}"))
            .1;
    }
    assert!(out.report.findings_in(Category::Equations).any(|f|
        matches!(&f.reason, Reason::OmittedEquations { count: 1, first } if first.contains("/equation[2]"))));
}

#[test]
fn converted_word_math_is_native_and_never_part_of_the_text() {
    for input in [
        DOCX.to_vec(),
        #[cfg(feature = "odt")]
        convert(WORD, FileFormat::Odt, &Options::new())
            .unwrap()
            .output,
    ] {
        let out = convert(&input, FileFormat::Rtf, &Options::new()).unwrap();
        let package = litchi_rtf::Package::from_bytes(&out.output).unwrap();
        assert_eq!(package.equation_count(), 9);
        assert!(!package.text().contains("frac"));
        assert_eq!(
            package.equation(0).unwrap().kind,
            litchi_rtf::MathZoneKind::Inline
        );
        assert_eq!(
            package.equation(1).unwrap().kind,
            litchi_rtf::MathZoneKind::Display
        );
        for (index, tag) in [
            (1, "<m:f>"),
            (2, "<m:rad>"),
            (3, "<m:nary>"),
            (4, "<m:m>"),
            (7, "<m:acc>"),
        ] {
            let xml = package.equation_omml(index, 8192).unwrap();
            assert!(xml.contains(tag), "{tag} in {xml}");
        }
    }
}

#[test]
fn local_story_offsets_survive_equal_body_positions() {
    let input = concat!(
        r"{\rtf1{\header Front{\mmath{\mr h}}Back}",
        r"Note{\footnote N{\mmath{\mr f}}Z}\par ",
        r"\trowd\cellx2400\cellx4800\pard\intbl ",
        r"A{\mmath{\mr x}}B\cell C{\mmath{\mr y}}D\cell\row}"
    );
    let out = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
    for (part, expected) in [
        ("document", &["A", "x", "B", "C", "y", "D"][..]),
        ("footnotes", &["N", "f", "Z"]),
        ("header1", &["Front", "h", "Back"]),
    ] {
        let xml = part_xml(&file, part);
        let mut rest = xml.as_str();
        for word in expected {
            rest = rest
                .split_once(&format!(">{word}<"))
                .unwrap_or_else(|| panic!("{part} misses {word}: {xml}"))
                .1;
        }
    }
}

#[test]
fn a_bookmark_inside_a_formula_is_reported_separately() {
    let input = br"{\rtf1 A{\mmath{\mr a{\*\bkmkstart mark}b{\*\bkmkend mark}}}B}";
    let out = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    assert!(out.report.findings_in(Category::Bookmarks).next().is_some());
    let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
    assert!(part_xml(&file, "document").contains("<m:oMath"));
}

#[test]
fn a_simple_equation_needs_no_text_fallback_in_strict_mode() {
    use litchi_docx::compose::{self, Block, Document, Inline, Paragraph};
    let docx = compose::write(&Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![Inline::Equation {
                latex: "x".into(),
                props: Default::default(),
            }],
            ..Default::default()
        })],
        ..Default::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let options = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let rtf = convert(&docx, FileFormat::Rtf, &options).unwrap().output;
    let package = litchi_rtf::Package::from_bytes(&rtf).unwrap();
    assert!(package.equation_omml(0, 1024).unwrap().contains(">x<"));
}

/// The body paragraphs of a DOC file, each equation written as `EQ`.
fn doc_paragraphs(bytes: &[u8]) -> Vec<String> {
    let file = litchi_doc::Package::from_bytes(bytes).unwrap();
    let document = file.document();
    let blocks = document.body_blocks().unwrap();
    blocks
        .elements()
        .unwrap()
        .into_iter()
        .filter_map(|element| match element {
            litchi_doc::Element::Paragraph(paragraph) => Some(
                paragraph
                    .runs()
                    .unwrap()
                    .iter()
                    .map(|run| {
                        if run.has_mtef_equation() {
                            "EQ".to_owned()
                        } else {
                            run.text().unwrap().to_string()
                        }
                    })
                    .collect::<String>()
                    .replace(" EMBED Equation.DSMT4  ", "")
                    .replace(|c: char| c.is_control(), ""),
            ),
            _ => None,
        })
        .collect()
}

#[test]
fn doc_equations_keep_their_place_beside_text_boxes_and_tracked_text() {
    const EQ: &str = r"{\mmath{\mr x}}";
    const BOX: &str = r"{\shp{\*\shpinst\shpleft0\shptop0\shpright2000\shpbottom900{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard box\par}}}";
    for (name, body, expected) in [
        (
            "box before",
            format!(r"One{BOX} more\par Two {EQ} end\par Three {EQ}\par"),
            &["Two EQ end", "Three EQ"][..],
        ),
        (
            "box and equation in one paragraph",
            format!(r"One {EQ} a{BOX} b {EQ} c\par Two {EQ}\par"),
            &["One EQ a b EQ c", "Two EQ"],
        ),
        (
            "two boxes",
            format!(r"A{BOX}\par B{BOX}\par{EQ}\par C {EQ} d\par"),
            &["EQ", "C EQ d"],
        ),
        (
            "box after",
            format!(r"One {EQ} a\par Two{BOX}\par"),
            &["One EQ a"],
        ),
        (
            "deleted text behind",
            format!(r"A {EQ}{{\deleted gone}} z\par"),
            &["A EQ"],
        ),
        (
            "inserted text behind",
            format!(r"A {EQ}{{\revised new}} z\par"),
            &["A EQnew z"],
        ),
        (
            "inside inserted text",
            format!(r"{{\revised n1 {EQ} n2}}\par"),
            &["n1 EQ n2"],
        ),
    ] {
        let input = format!(r"{{\rtf1\ansi {body}}}");
        let out = convert(input.as_bytes(), FileFormat::Doc, &Options::new())
            .unwrap_or_else(|error| panic!("{name}: {error}"));
        let found = doc_paragraphs(&out.output);
        for part in expected {
            assert!(
                found.iter().any(|text| text.contains(part)),
                "{name}: {part:?} missing in {found:?}"
            );
        }
        assert_eq!(
            found.concat().matches("EQ").count(),
            body.matches(EQ).count(),
            "{name}: {found:?}"
        );
    }
}

#[test]
fn an_equation_that_a_doc_cannot_take_is_left_out_with_a_warning() {
    use litchi_docx::compose::{self, Block, Document, Inline, Paragraph};
    let equation = |latex: &str| Inline::Equation {
        latex: latex.into(),
        props: Default::default(),
    };
    let text = |text: &str| Inline::Text {
        text: text.into(),
        props: Default::default(),
    };
    let docx = compose::write(&Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![
                text("A "),
                Inline::FieldBegin(Default::default()),
                Inline::FieldCode {
                    code: " HYPERLINK \"https://example.org/\" ".into(),
                    props: Default::default(),
                },
                Inline::FieldSeparator(Default::default()),
                text("link"),
                equation("x"),
                text("text"),
                Inline::FieldEnd(Default::default()),
                text(" B "),
                equation("y"),
                text(" C"),
            ],
            ..Default::default()
        })],
        ..Default::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let out = convert(&docx, FileFormat::Doc, &Options::new()).unwrap();
    let found = doc_paragraphs(&out.output).concat();
    assert!(found.contains("linktext"), "{found}");
    assert!(found.contains("B EQ C"), "{found}");
    assert_eq!(
        out.report
            .findings_in(Category::Equations)
            .filter(|f| matches!(f.reason, Reason::NotRepresentable))
            .count(),
        1,
        "{:?}",
        out.report
    );
}

#[test]
fn equations_and_deletions_share_story_offsets_in_source_order() {
    const DRAWING: &str =
        r"{\shp{\*\shpinst\shpleft0\shptop0\shpright280\shpbottom280{\sp{\sn shapeType}{\sv 75}}}}";
    let eq = r"{\mmath{\mr x}}";
    let del = r"{\deleted old}";
    for (content, expected) in [
        (format!("{eq}{DRAWING}{del}"), &["x", "old"][..]),
        (format!("{del}{DRAWING}{eq}"), &["old", "x"]),
        (
            format!(r"{del}{eq}{{\deleted gone}}"),
            &["old", "x", "gone"],
        ),
        (
            format!(r"{eq}C{del}{{\mmath{{\mr y}}}}"),
            &["x", "C", "old", "y"],
        ),
    ] {
        let input = format!(r"{{\rtf1{{\header H{content}I\par}}A{{\footnote N{content}Z}}B}}");
        let out = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
        for part in ["header1", "footnotes"] {
            let xml = part_xml(&file, part);
            assert!(xml.contains("<w:delText>old</w:delText>"), "{xml}");
            let mut rest = xml.as_str();
            for word in expected {
                rest = rest
                    .split_once(&format!(">{word}<"))
                    .unwrap_or_else(|| panic!("{part} misses {word}: {xml}"))
                    .1;
            }
        }
    }
}

#[test]
fn a_deleted_equation_contributes_no_object_to_the_current_paragraph() {
    let source = br"{\rtf1 A{\deleted{\mmath{\mr x}}}B{\mmath{\mr y}}C}";
    let out = convert(source, FileFormat::Docx, &Options::new()).unwrap();
    let file = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let xml = part_xml(&file, "document");
    assert!(!xml.contains(">x<"), "{xml}");
    assert_eq!(xml.matches(">y<").count(), 1);
}

#[test]
fn doc_batches_adjacent_equations_across_paragraphs() {
    let mut source = String::from(r"{\rtf1 ");
    for _ in 0..250 {
        source.push_str(r"A{\mmath{\mr x}}{\mmath{\mr y}}{\b B}\par ");
    }
    source.push_str("End}");
    let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
    let doc = pkg.document();
    let paragraphs = doc.paragraphs().unwrap();
    assert_eq!(paragraphs.len(), 251);
    for paragraph in &paragraphs[..250] {
        assert_eq!(paragraph.equations_as_latex().unwrap(), ["x", "y"]);
        for run in paragraph
            .runs()
            .unwrap()
            .iter()
            .filter(|r| r.has_mtef_equation())
        {
            assert_eq!(run.bold(), Some(true));
        }
        let text = paragraph.text().unwrap();
        assert!(text.starts_with('A') && text.ends_with('B'), "{text:?}");
    }
    assert_eq!(paragraphs[250].text().unwrap(), "End");
}
