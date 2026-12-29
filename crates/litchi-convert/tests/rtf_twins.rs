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
        "word-layout-extensions",
        "read",
        "body",
        "The RTF reader keeps the SYMBOL field but not the character it shows.",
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

#[test]
fn ungrouped_character_colours_change_at_the_control() {
    use litchi_docx::compose::{Block, Highlight, Inline};
    let input = br"{\rtf1\ansi{\colortbl;\red255\green255\blue0;\red255\green0\blue0;}\highlight1 A\highlight0 B\chcbpat1 C\chcbpat2\ul D\ulc1 E\plain F\cb2 G\par}";
    let docx = converted(input, FileFormat::Docx);
    let pkg = litchi_docx::Package::from_bytes(&docx).unwrap();
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    let Block::Paragraph(p) = &doc.body[0] else {
        panic!()
    };
    let runs: Vec<_> = p
        .inlines
        .iter()
        .filter_map(|i| match i {
            Inline::Text { text, props } => Some((text.as_str(), props)),
            _ => None,
        })
        .collect();
    assert_eq!(
        runs.iter().map(|r| r.0).collect::<Vec<_>>(),
        ["A", "B", "C", "D", "E", "F", "G"]
    );
    let yellow = litchi_core::RGBColor::new(255, 255, 0);
    let red = litchi_core::RGBColor::new(255, 0, 0);
    assert_eq!(runs[0].1.highlight, Some(Highlight::Yellow));
    assert_eq!(runs[1].1.highlight, Some(Highlight::None));
    assert!(runs[1].1.shading.is_none());
    assert_eq!(runs[2].1.shading.unwrap().fill, Some(yellow));
    assert_eq!(runs[3].1.shading.unwrap().fill, Some(red));
    assert!(runs[3].1.underline_color.is_none());
    assert_eq!(runs[4].1.underline_color, Some(yellow));
    assert!(runs[5].1.shading.is_none());
    assert_eq!(runs[6].1.shading.unwrap().fill, Some(red));
}

#[test]
fn ungrouped_paragraph_background_stops_at_its_own_mark() {
    use litchi_docx::compose::Block;
    let input =
        br"{\rtf1\ansi{\colortbl;\red10\green20\blue30;}\cbpat1 First\par\cbpat0 Second\par}";
    let docx = converted(input, FileFormat::Docx);
    let pkg = litchi_docx::Package::from_bytes(&docx).unwrap();
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    let fills: Vec<_> = doc
        .body
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(p) => Some(p.props.shading.and_then(|s| s.fill)),
            _ => None,
        })
        .collect();
    assert_eq!(fills, [Some(litchi_core::RGBColor::new(10, 20, 30)), None]);
}

#[test]
fn highlight_findings_count_spans_without_double_counting_paragraph_marks() {
    use litchi_convert::{Location, Reason, Severity, Story};
    let input = br"{\rtf1\ansi{\colortbl;\red10\green20\blue30;\red255\green0\blue0;}{\header\highlight1 Heading\par}{\footer\highlight1 Footer\par}\highlight1 First\b  bold\b0  plain\par\chcbpat2 Second\par}";
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    litchi_docx::Package::from_bytes(&result.output).unwrap();
    let findings: Vec<_> = result
        .report
        .findings()
        .iter()
        .filter(|f| matches!(&f.reason,Reason::UnmappedSourceItem{name} if name=="RTF highlight1"))
        .collect();
    assert_eq!(findings.len(), 4, "{findings:?}");
    for (story, index, severity) in [
        (Story::Header, 0, Severity::Degraded),
        (Story::Footer, 0, Severity::Degraded),
        (Story::Main, 0, Severity::Degraded),
        (Story::Main, 1, Severity::Dropped),
    ] {
        assert!(
            findings
                .iter()
                .any(|f| f.location == Location::Paragraph { story, index }
                    && f.severity == severity)
        );
    }
}

#[test]
fn invalid_colour_references_cannot_wrap_into_the_palette() {
    use litchi_convert::{Category, Location, Reason, Story};
    for control in [
        "highlight65537",
        "highlight-65535",
        "highlight99",
        "cf65537",
        "cf-65535",
        "cf99",
    ] {
        let input = format!(
            r"{{\rtf1\ansi{{\colortbl;\red255\green255\blue0;}}First\par\{control} Marked\par}}"
        );
        let result = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        let props = marked_run(&result.output);
        assert!(
            props.highlight.is_none() && props.color.flatten().is_none(),
            "{control}"
        );
        let unreadable: Vec<_> = result
            .report
            .findings_in(Category::CharacterFormatting)
            .filter(|f| {
                matches!(&f.reason, Reason::UnreadableColorSelector {control:word,index}
                if format!("{word}{index}")==control)
            })
            .map(|f| f.location)
            .collect();
        assert_eq!(
            unreadable,
            [Location::Paragraph {
                story: Story::Main,
                index: 1
            }],
            "{control}"
        );
    }
}

#[test]
fn colour_losses_are_independent_of_unrelated_formatting() {
    use litchi_convert::{Location, Reason, Story};
    for (body, expected) in [
        (r"\cf99 A\chcbpat1 B\cb1 C\b D", vec!["cf99"]),
        (r"\cb99 A\chcbpat1 B\cf1 C", vec!["cb99"]),
        (
            r"\cf99\highlight98 A\chcbpat97 B\i C",
            vec!["cf99", "highlight98", "chcbpat97"],
        ),
        (r"\ulc98 A\cf1 B\highlight1 C", vec!["ulc98"]),
        (r"\cf99 A\cf1 B\cf99 C", vec!["cf99", "cf99"]),
    ] {
        let input = format!(r"{{\rtf1\ansi{{\colortbl;\red255\green255\blue0;}}{body}\par}}");
        let result = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        litchi_docx::Package::from_bytes(&result.output).unwrap();
        let selectors: Vec<_> = result
            .report
            .findings()
            .iter()
            .filter_map(|f| match &f.reason {
                Reason::UnreadableColorSelector { control, index } => {
                    assert_eq!(
                        f.location,
                        Location::Paragraph {
                            story: Story::Main,
                            index: 0
                        }
                    );
                    Some(format!("{control}{index}"))
                },
                _ => None,
            })
            .collect();
        assert_eq!(selectors, expected, "{body}");
    }
}

#[test]
fn original_colour_tokens_survive_overflow_repair_in_reports() {
    use litchi_convert::{Error, Location, OnLoss, Reason, Story};
    for control in [
        "cf",
        "cb",
        "chcbpat",
        "chcfpat",
        "highlight",
        "ulc",
        "cbpat",
        "cfpat",
    ] {
        let input = format!(
            r"{{\rtf1\ansi{{\colortbl;\red255\green255\blue0;}}First\par A\{control}4294967297 B\b C\par}}"
        );
        let result = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        litchi_docx::Package::from_bytes(&result.output).unwrap();
        let losses: Vec<_>=result.report.findings().iter().filter(|f|matches!(&f.reason,
            Reason::UnreadableColorSelector{control:word,index} if word==control && index=="4294967297")).map(|f|f.location).collect();
        assert_eq!(
            losses,
            [Location::Paragraph {
                story: Story::Main,
                index: 1
            }],
            "{control}: {:?}",
            result.report
        );
        assert!(matches!(
            convert(
                input.as_bytes(),
                FileFormat::Docx,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn invalid_selectors_use_the_native_footnote_and_endnote_ordinals() {
    use litchi_convert::{Location, Reason, Story};
    let input=br"{\rtf1\ansi{\colortbl;\red255\green255\blue0;}A{\footnote\highlight99 F}B{\footnote\ftnalt\highlight65537 E}C{\footnote\ftnalt\cf99 E2}D{\footnote\cf65537 F2}\par}";
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let pkg = litchi_docx::Package::from_bytes(&result.output).unwrap();
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    assert_eq!((doc.footnotes.len(), doc.endnotes.len()), (2, 2));
    let notes: Vec<_> = result
        .report
        .findings()
        .iter()
        .filter_map(|f| {
            matches!(&f.reason, Reason::UnreadableColorSelector { .. }).then_some(f.location)
        })
        .collect();
    assert_eq!(
        notes,
        [
            Location::Note {
                story: Story::Footnote,
                index: 0
            },
            Location::Note {
                story: Story::Endnote,
                index: 0
            },
            Location::Note {
                story: Story::Endnote,
                index: 1
            },
            Location::Note {
                story: Story::Footnote,
                index: 1
            }
        ]
    );
}

#[test]
fn explicit_paragraph_mark_colours_survive_group_and_plain_resets() {
    use litchi_convert::OnLoss;
    use litchi_docx::compose::Block;
    for body in [
        r"A\cf3 B\par C\plain D\par",
        r"\cf3 A{\plain B}C\par",
        r"\cf3 A\plain B\cf3 C\par",
    ] {
        let input = format!(
            r"{{\rtf1\ansi{{\colortbl;\red255\green255\blue0;\red34\green68\blue136;\red255\green0\blue0;}}{body}}}"
        );
        let result = convert(
            input.as_bytes(),
            FileFormat::Docx,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        let package = litchi_docx::Package::from_bytes(&result.output).unwrap();
        let (doc, _) = litchi_docx::compose::read(&package).unwrap();
        let Block::Paragraph(first) = &doc.body[0] else {
            panic!()
        };
        assert_eq!(
            first.mark.color.flatten(),
            Some(litchi_core::RGBColor::new(255, 0, 0))
        );
        if let Some(Block::Paragraph(second)) = doc.body.get(1) {
            assert_eq!(second.mark.color.flatten(), None);
        }
    }
}

#[test]
fn invalid_selectors_distinguish_cells_and_their_notes_from_body_text() {
    use litchi_convert::{Location, Story};
    let input = br"{\rtf1\ansi\trowd\cellx2400\cellx4800\pard\intbl \cf93 A{\footnote\cf94 F}\cell \cf95 B\cell\row\pard\cf96 C{\footnote\ftnalt\cf97 E}\par}";
    let cell = |column| Location::TableCell {
        table: 0,
        row: 0,
        column,
    };
    let note = |story| Location::Note { story, index: 0 };
    let main = Location::Paragraph {
        story: Story::Main,
        index: 0,
    };
    assert_eq!(
        selector_locations(input),
        // Each finding is reported once its location is known.
        [
            ("94".into(), note(Story::Footnote)),
            ("93".into(), cell(0)),
            ("95".into(), cell(1)),
            ("97".into(), note(Story::Endnote)),
            ("96".into(), main),
        ]
    );
}

fn selector_locations(input: &[u8]) -> Vec<(String, litchi_convert::Location)> {
    use litchi_convert::Reason;
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let package = litchi_docx::Package::from_bytes(&result.output).unwrap();
    litchi_docx::compose::read(&package).unwrap();
    result
        .report
        .findings()
        .iter()
        .filter_map(|f| match &f.reason {
            Reason::UnreadableColorSelector { index, .. } => Some((index.clone(), f.location)),
            _ => None,
        })
        .collect()
}

#[test]
fn implicit_story_endings_and_shape_text_have_independent_selector_positions() {
    use litchi_convert::{Location, Story};
    let headers = br"{\rtf1\ansi{\headerl\cf91 L}{\headerr\cf92 R\par}{\headerf\cf93 F}{\footer\cf94 Y}X\par}";
    let paragraph = |story, index| Location::Paragraph { story, index };
    assert_eq!(
        selector_locations(headers),
        [
            ("91".into(), paragraph(Story::Header, 0)),
            ("92".into(), paragraph(Story::Header, 1)),
            ("93".into(), paragraph(Story::Header, 2)),
            ("94".into(), paragraph(Story::Footer, 0)),
        ]
    );
    let comments = br"{\rtf1\ansi A{\*\atnid AB}{\*\atnauthor Ann}\chatn{\*\annotation\cf91 Q}B{\*\atnid CD}{\*\atnauthor Sid}\chatn{\*\annotation\cf92 P}C}";
    let comment = |index| Location::Note {
        story: Story::Comment,
        index,
    };
    assert_eq!(
        selector_locations(comments),
        [("91".into(), comment(0)), ("92".into(), comment(1))]
    );
    let text_box = br"{\rtf1\ansi A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt \highlight65537 T}}}B\par}";
    assert_eq!(
        selector_locations(text_box),
        [("65537".into(), paragraph(Story::TextBox, 0))]
    );
}

#[test]
fn negative_zero_is_an_automatic_colour_in_strict_mode() {
    use litchi_convert::OnLoss;
    let output = |index: &str| {
        let input =
            format!(r"{{\rtf1\ansi{{\colortbl;\red255\green0\blue0;}}\cf1 X\cf{index} Y\par}}");
        convert(
            input.as_bytes(),
            FileFormat::Docx,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap()
        .output
    };
    let expected = output("0");
    litchi_docx::Package::from_bytes(&expected).unwrap();
    for spelling in ["-0", "-0000"] {
        assert_eq!(output(spelling), expected);
    }
}

#[test]
fn nested_cell_selectors_use_the_enclosing_table() {
    use litchi_convert::{Location, Story};
    let table = Location::Table { index: 0 };
    let outer = Location::TableCell {
        table: 0,
        row: 0,
        column: 0,
    };
    let main = Location::Paragraph {
        story: Story::Main,
        index: 0,
    };
    let grouped = concat!(
        r"{\rtf1\ansi\trowd\cellx5000\intbl\itap1 A{\intbl\itap2\cf99 X\nestcell}",
        r"{\intbl\itap2\cf99 Y\nestcell}{\*\nesttableprops\itap2\trowd\cellx1000\cellx2000\nestrow}",
        r"{\nonesttables\par}\intbl\itap1 B\cell\row\pard Body\par}",
    ).as_bytes();
    assert_eq!(
        selector_locations(grouped),
        [("99".into(), table), ("99".into(), table)]
    );
    let deep = concat!(
        r"{\rtf1\ansi\trowd\cellx5000\intbl\itap1 \cf90 Outer \intbl\itap2 \cf91 A",
        r"\intbl\itap3 \cf92 child-a\nestcell\intbl\itap3 \cf93 child-b\nestcell",
        r"{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored}",
        r"\intbl\itap2 \cf94 B\nestcell\intbl\itap2 \cf95 D\nestcell",
        r"{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables ignored}\intbl\itap1 \cf96 tail",
        r"\cell\row\pard \cf97 Body\par}",
    ).as_bytes();
    // Outer text without its own paragraph mark before the nested cell can
    // only be placed in the enclosing table.
    assert_eq!(
        selector_locations(deep),
        [
            ("90".into(), table),
            ("91".into(), table),
            ("92".into(), table),
            ("93".into(), table),
            ("94".into(), table),
            ("95".into(), table),
            ("96".into(), outer),
            ("97".into(), main),
        ]
    );
    let definitions = concat!(
        r"{\rtf1\ansi\trowd\cellx5000\intbl\itap1 O \intbl\itap2 One\nestcell\intbl\itap2 Two\nestcell",
        r"{\*\nesttableprops\trowd\clcbpat91\cellx1000\clcbpat92\cellx2000\nestrow}{\nonesttables ignored}",
        r"\intbl\itap1 After\cell\row\pard \cf93 Body\par}",
    ).as_bytes();
    assert_eq!(
        selector_locations(definitions),
        [
            ("91".into(), table),
            ("92".into(), table),
            ("93".into(), main)
        ]
    );
}

#[test]
fn paragraph_defaults_do_not_end_a_table_row() {
    use litchi_convert::{Location, Story};
    let main = Location::Paragraph {
        story: Story::Main,
        index: 0,
    };
    let cell = |table, column| Location::TableCell {
        table,
        row: 0,
        column,
    };
    let rows = concat!(
        r"{\rtf1\ansi\trowd\cellx2000\cellx4000\pard\intbl\cf91 A\cell\cf92 B\cell\pard\row\pard\cf93 End\par",
        r"\trowd\cellx2000\cellx4000\pard\intbl\cf94 C\cell\cf95 D\cell\row\pard End\par}",
    ).as_bytes();
    assert_eq!(
        selector_locations(rows),
        [
            ("91".into(), cell(0, 0)),
            ("92".into(), cell(0, 1)),
            ("94".into(), cell(1, 0)),
            ("95".into(), cell(1, 1)),
            ("93".into(), main),
        ]
    );
    let early = concat!(
        r"{\rtf1\ansi\trowd\cellx2000\cellx4000\pard\cf91\intbl A\cell\pard\cf92\intbl B",
        r"\cell\row\pard\cf93 End\par}",
    )
    .as_bytes();
    // A selector before \intbl belongs to the cell its text enters.
    assert_eq!(
        selector_locations(early),
        [
            ("91".into(), cell(0, 0)),
            ("92".into(), cell(0, 1)),
            ("93".into(), main)
        ]
    );
}

#[test]
fn moving_a_cell_note_reports_its_original_anchor() {
    use litchi_convert::{Category, Error, Location, OnLoss, Reason};
    let input = br"{\rtf1\ansi\trowd\cellx2400\cellx4800\pard\intbl A{\footnote F}\cell B\cell\row\pard C\par}";
    let result = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let pkg = litchi_docx::Package::from_bytes(&result.output).unwrap();
    let (doc, _) = litchi_docx::compose::read(&pkg).unwrap();
    assert_eq!(doc.footnotes.len(), 1);
    let anchor = result.report.findings_in(Category::Tables)
        .find(|f| matches!(&f.reason, Reason::UnmappedSourceItem { name } if name == r"Body/cell/Text/\footnote")).unwrap();
    assert_eq!(
        anchor.location,
        Location::TableCell {
            table: 0,
            row: 0,
            column: 0
        }
    );
    assert!(
        matches!(convert(input, FileFormat::Docx, &Options::new().on_loss(OnLoss::Fail)),Err(Error::LossRefused {finding}) if *finding == *anchor)
    );
}

#[test]
fn rtf_link_label_can_override_hidden_surroundings() {
    let source =
        br#"{\rtf1\ansi\pard {\v {\field{\*\fldinst HYPERLINK "u"}{\fldrslt \v0 Lk}}Marked}\par}"#;
    let docx = converted(source, FileFormat::Docx);
    let package = litchi_docx::Package::from_bytes(&docx).unwrap();
    let xml = package.part_xml("/word/document.xml").unwrap().unwrap();
    let (label, _) = std::str::from_utf8(&xml)
        .unwrap()
        .split_once("</w:hyperlink>")
        .unwrap();
    assert!(label.contains(">Lk</w:t>"));
    assert!(!label.contains("<w:vanish/>"), "{label}");
    assert_eq!(marked_run(&docx).hidden, Some(true));

    // A result before the instruction lacks a confirmed displayed run.
    let reversed =
        br#"{\rtf1\ansi\pard {\v {\field{\fldrslt Private}{\*\fldinst HYPERLINK "u"}}Marked}\par}"#;
    let bytes = converted(reversed, FileFormat::Docx);
    let package = litchi_docx::Package::from_bytes(&bytes).unwrap();
    let xml = package.part_xml("/word/document.xml").unwrap().unwrap();
    let xml = std::str::from_utf8(&xml).unwrap();
    if let Some((before, _)) = xml.split_once(">Private</w:t>") {
        assert!(before.contains("<w:vanish/>"));
    }
}
