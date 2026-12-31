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
