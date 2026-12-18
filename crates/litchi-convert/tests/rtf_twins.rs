//! Compare both adapters with the Word-saved RTF and DOCX versions of each document.
#![cfg(feature = "rtf")]

mod common;

use common::word::word_snapshot;
use litchi_convert::{FileFormat, Options, convert};

fn converted(bytes: &[u8], target: FileFormat) -> Vec<u8> {
    convert(bytes, target, &Options::new()).unwrap().output
}

// Each exception applies to one Word-saved twin, one direction and one
// snapshot field. A disappearing difference must be removed from this list.
const EXCEPTIONS: &[(&str, &str, &str, &str)] = &[
    (
        "word-layout-extensions",
        "read",
        "fields",
        "Word stores the RTF symbol as a SYMBOL field and the DOCX symbol as a run.",
    ),
    (
        "word-mailmerge-fields",
        "read",
        "fields",
        "The RTF IF instruction contains a nested merge field within its instruction.",
    ),
    (
        "word-math-navigation",
        "read",
        "body",
        "The RTF stores the table-of-contents title and cached entries in the body.",
    ),
    (
        "word-math-navigation",
        "read",
        "hyperlinks",
        "The DOCX contents entries have generated bookmark links.",
    ),
    (
        "word-math-navigation",
        "write",
        "body",
        "The RTF writer emits the LaTeX text of Office Math equations.",
    ),
    (
        "word-tables-layout",
        "write",
        "body",
        "Nested RTF table cells are flattened inside the outer cell.",
    ),
    (
        "word-tracked-moves",
        "read",
        "body",
        "The RTF move range omits the DOCX source paragraph's duplicate text.",
    ),
    (
        "word-vector-diagram",
        "read",
        "fields",
        "The RTF vector group is wrapped in a SHAPE field.",
    ),
    (
        "word-vector-diagram",
        "read",
        "images",
        "The RTF includes separate compatibility preview pictures.",
    ),
    (
        "word-vector-diagram",
        "read",
        "body",
        "The RTF SHAPE result exposes drawing properties in place of the SVG label.",
    ),
    (
        "word-vector-diagram",
        "write",
        "fields",
        "The DOCX drawing has no SHAPE field wrapper.",
    ),
    (
        "word-vector-diagram",
        "write",
        "images",
        "The DOCX drawing supplies a single compatible preview.",
    ),
    (
        "word-vector-diagram",
        "write",
        "body",
        "The DOCX vector-group label differs from the RTF cached SHAPE result.",
    ),
    (
        "word-visual-objects",
        "read",
        "body",
        "The RTF text-box contents have spaces at their anchors.",
    ),
    (
        "word-visual-objects",
        "read",
        "images",
        "The floating picture's alternate representation has no body picture anchor.",
    ),
    (
        "word-visual-objects",
        "write",
        "body",
        "DOCX text-box anchors abut their surrounding text.",
    ),
    (
        "word-visual-objects",
        "write",
        "images",
        "The DOCX includes a third picture placement.",
    ),
];

#[test]
fn word_saved_twins_preserve_their_stories_and_structure() {
    let mut differences = Vec::new();
    let mut remaining = EXCEPTIONS.to_vec();
    for pair in common::pairs(FileFormat::Rtf, FileFormat::Docx) {
        let native = pair.twin_bytes();
        let from_rtf = word_snapshot(
            &converted(&pair.source_bytes(), FileFormat::Docx),
            FileFormat::Docx,
        );
        let original = word_snapshot(&native, FileFormat::Docx);
        let roundtrip = word_snapshot(
            &converted(&converted(&native, FileFormat::Rtf), FileFormat::Docx),
            FileFormat::Docx,
        );
        for (direction, actual, expected) in [
            ("read", &from_rtf, &original),
            ("write", &roundtrip, &from_rtf),
        ] {
            for (field, left, right) in actual.fields_differing(expected) {
                if let Some(i) = remaining.iter().position(|&(stem, way, name, _)| {
                    stem == pair.stem && way == direction && name == field
                }) {
                    remaining.swap_remove(i);
                } else {
                    differences.push(format!(
                        "{} {direction} {field}: {left} vs {right}",
                        pair.stem
                    ));
                }
            }
        }
    }
    assert!(
        remaining.is_empty(),
        "obsolete twin exceptions: {remaining:?}"
    );
    assert!(differences.is_empty(), "{}", differences.join("\n"));
}

fn marked_run(bytes: &[u8]) -> litchi_docx::compose::RunProps {
    use litchi_docx::compose::{Block, Inline};
    let pkg = litchi_docx::Package::from_bytes(bytes).unwrap();
    let (model, _) = litchi_docx::compose::read(&pkg).unwrap();
    model
        .body
        .into_iter()
        .find_map(|block| {
            let Block::Paragraph(p) = block else {
                return None;
            };
            p.inlines.into_iter().find_map(|item| match item {
                Inline::Text { text, props } if text == "Marked" => Some(props),
                _ => None,
            })
        })
        .unwrap()
}

#[test]
fn highlight_and_shading_remain_independent_through_both_word_adapters() {
    use litchi_docx::compose::Highlight;
    let input = br"{\rtf1\ansi{\colortbl;\red255\green255\blue0;\red12\green34\blue56;}Before {\highlight1\chcbpat2 Marked} after\par}";
    let docx = converted(input, FileFormat::Docx);
    let rtf = converted(&docx, FileFormat::Rtf);
    let pkg = litchi_rtf::Package::from_bytes(&rtf).unwrap();
    let mark = pkg
        .raw()
        .blocks()
        .iter()
        .find(|b| b.formatting.highlight_color.is_some())
        .unwrap();
    assert!(
        mark.formatting
            .character_shading
            .unwrap()
            .background_color
            .is_some()
    );
    for bytes in [docx, converted(&rtf, FileFormat::Docx)] {
        let props = marked_run(&bytes);
        assert_eq!(props.highlight, Some(Highlight::Yellow));
        assert_eq!(
            props.shading.unwrap().fill,
            Some(litchi_core::RGBColor::new(12, 34, 56))
        );
    }
}

#[test]
fn off_palette_highlight_keeps_the_colour_and_reports_the_change_to_shading() {
    use litchi_convert::{Category, Error, OnLoss, Reason};
    let input =
        br"{\rtf1\ansi{\colortbl;\red10\green20\blue30;}Before {\highlight1 Marked} after\par}";
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let props = marked_run(&result.output);
    assert!(props.highlight.is_none());
    assert_eq!(
        props.shading.unwrap().fill,
        Some(litchi_core::RGBColor::new(10, 20, 30))
    );
    assert!(
        result
            .report
            .findings_in(Category::CharacterFormatting)
            .any(
                |f| matches!(&f.reason, Reason::UnmappedSourceItem{name} if name=="RTF highlight1")
            )
    );
    assert!(matches!(
        convert(
            input,
            FileFormat::Docx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn paragraph_fill_survives_docx_and_rtf_without_coloring_the_run() {
    use litchi_docx::compose::Block;
    let input = br"{\rtf1\ansi{\colortbl;\red34\green56\blue78;}\pard\cbpat1 Marked\par}";
    let docx = converted(input, FileFormat::Docx);
    let rtf = converted(&docx, FileFormat::Rtf);
    let pkg = litchi_rtf::Package::from_bytes(&rtf).unwrap();
    assert!(
        pkg.raw()
            .blocks()
            .iter()
            .any(|b| b.paragraph.shading.background_color == Some(1))
    );
    for bytes in [docx, converted(&rtf, FileFormat::Docx)] {
        let package = litchi_docx::Package::from_bytes(&bytes).unwrap();
        let (model, _) = litchi_docx::compose::read(&package).unwrap();
        let Block::Paragraph(p) = &model.body[0] else {
            panic!("expected a paragraph")
        };
        assert_eq!(
            p.props.shading.unwrap().fill,
            Some(litchi_core::RGBColor::new(34, 56, 78))
        );
        assert!(marked_run(&bytes).shading.is_none());
    }
}

#[test]
fn off_palette_highlight_cannot_replace_an_explicit_background() {
    use litchi_convert::{Category, Reason, Severity};
    let input = br"{\rtf1\ansi{\colortbl;\red10\green20\blue30;\red50\green60\blue70;}Before {\highlight1\chcbpat2 Marked} after\par}";
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let props = marked_run(&result.output);
    assert_eq!(
        props.shading.unwrap().fill,
        Some(litchi_core::RGBColor::new(50, 60, 70))
    );
    assert!(
        result
            .report
            .findings_in(Category::CharacterFormatting)
            .any(|f| f.severity == Severity::Dropped
                && matches!(&f.reason, Reason::UnmappedSourceItem{name} if name=="RTF highlight1"))
    );
}

#[test]
fn implicit_rtf_background_does_not_introduce_a_formatting_loss() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/fdo47764.rtf"
    );
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    assert!(result.report.is_lossless(), "{:?}", result.report);
    let output = litchi_docx::Package::from_bytes(&result.output).unwrap();
    let (model, _) = litchi_docx::compose::read(&output).unwrap();
    let litchi_docx::compose::Block::Paragraph(p) = &model.body[0] else {
        panic!("expected a paragraph")
    };
    assert_eq!(p.props.shading, None);
}

#[test]
fn nil_shading_does_not_activate_a_dormant_docx_fill() {
    use litchi_convert::{Category, Error, OnLoss};
    use litchi_docx::compose::{self, Block, Document, Inline, Paragraph, Shading, ShadingPattern};

    for pattern in [ShadingPattern::NIL, ShadingPattern(0), ShadingPattern(1)] {
        let mut doc = Document::default();
        let mut paragraph = Paragraph::default();
        let shade = Some(Shading {
            pattern,
            color: (pattern == ShadingPattern(1)).then_some(litchi_core::RGBColor::new(0, 255, 0)),
            fill: Some(litchi_core::RGBColor::new(255, 255, 0)),
        });
        paragraph.props.shading = shade;
        paragraph.inlines.push(Inline::Text {
            text: "Marked".into(),
            props: compose::RunProps {
                shading: shade,
                ..Default::default()
            },
        });
        doc.body.push(Block::Paragraph(paragraph));
        let input = compose::write(&doc).unwrap().package.to_bytes().unwrap();
        assert_eq!(marked_run(&input).shading.unwrap().pattern, pattern);
        let result = convert(&input, FileFormat::Rtf, &Options::new()).unwrap();
        let output = litchi_rtf::Package::from_bytes(&result.output).unwrap();
        let first = &output.raw().blocks()[0];
        let color = |index| {
            let table = output.raw().color_table();
            if table.is_automatic(index) {
                return None;
            }
            table.get(index).map(|c| (c.red, c.green, c.blue))
        };
        let expected = match pattern {
            ShadingPattern::NIL => None,
            ShadingPattern(1) => Some((0, 255, 0)),
            _ => Some((255, 255, 0)),
        };
        assert_eq!(
            first.paragraph.shading.background_color.and_then(color),
            expected
        );
        assert_eq!(
            first
                .formatting
                .character_shading
                .unwrap()
                .background_color
                .and_then(color),
            expected
        );
        if pattern == ShadingPattern::NIL {
            assert!(
                result
                    .report
                    .findings_in(Category::ParagraphFormatting)
                    .next()
                    .is_some()
            );
            assert!(matches!(
                convert(
                    &input,
                    FileFormat::Rtf,
                    &Options::new().on_loss(OnLoss::Fail)
                ),
                Err(Error::LossRefused { .. })
            ));
        }
    }
}
